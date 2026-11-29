import { useEffect, useState } from 'react';
import { ChevronLeft, ChevronRight, FunctionSquare, Table2 } from 'lucide-react';
import type { XlsxCellData, XlsxSheetSnapshot, XlsxSnapshot } from '../../../types/api';
import {
  colNumberToLetters,
  normalizeHexColor,
  parseCellAddress,
  resolveWebFontStack,
} from './previewUtils';

function parseMergedRanges(mergedList?: string[]): {
  anchors: Map<string, { rowSpan: number; colSpan: number }>;
  skipped: Set<string>;
} {
  const anchors = new Map<string, { rowSpan: number; colSpan: number }>();
  const skipped = new Set<string>();
  if (!Array.isArray(mergedList)) return { anchors, skipped };

  for (const rangeStr of mergedList) {
    const parts = String(rangeStr).split(':');
    if (parts.length !== 2) continue;
    const start = parseCellAddress(parts[0]);
    const end = parseCellAddress(parts[1]);
    if (!start || !end) continue;

    const rMin = Math.min(start.row, end.row);
    const rMax = Math.max(start.row, end.row);
    const cMin = Math.min(start.col, end.col);
    const cMax = Math.max(start.col, end.col);
    anchors.set(`${rMin}:${cMin}`, {
      rowSpan: rMax - rMin + 1,
      colSpan: cMax - cMin + 1,
    });
    for (let r = rMin; r <= rMax; r++) {
      for (let c = cMin; c <= cMax; c++) {
        if (r !== rMin || c !== cMin) {
          skipped.add(`${r}:${c}`);
        }
      }
    }
  }
  return { anchors, skipped };
}

export function XlsxGridViewer({
  snapshot,
  onRequestPage,
}: {
  snapshot: XlsxSnapshot;
  onRequestPage?: (sheetName: string, rowOffset: number, rowLimit: number) => Promise<void>;
}) {
  const sheets = Array.isArray(snapshot.sheets) ? snapshot.sheets : [];
  const [sheetIdx, setSheetIdx] = useState(0);
  const [rowPage, setRowPage] = useState(0);
  const [pageLoading, setPageLoading] = useState(false);
  const [selectedCell, setSelectedCell] = useState<{ addr: string; formula: string; val: string }>({
    addr: 'A1',
    formula: '',
    val: '',
  });

  useEffect(() => {
    setSheetIdx(0);
    setRowPage(0);
  }, [sheets.length]);

  if (!sheets.length) {
    return (
      <div className="p-8 text-center text-xs text-slate-500">
        Bảng tính Excel chưa có dữ liệu sheet để hiển thị.
      </div>
    );
  }

  const active: XlsxSheetSnapshot = sheets[sheetIdx] || sheets[0];
  const rowMap = new Map<number, Map<number, XlsxCellData>>();
  let detectedMaxCol = active.stats?.max_column || 0;

  if (Array.isArray(active.rows) && active.rows.length > 0) {
    active.rows.forEach((rowObj, rIdx) => {
      const rowNum = rowObj.row_number || rIdx + 1;
      const colsMap = rowMap.get(rowNum) || new Map<number, XlsxCellData>();
      (rowObj.cells || []).forEach((cell) => {
        const colIdx = cell.column_number || 1;
        colsMap.set(colIdx, cell);
        if (colIdx > detectedMaxCol) detectedMaxCol = colIdx;
      });
      rowMap.set(rowNum, colsMap);
    });
  } else if (Array.isArray(active.cells)) {
    active.cells.forEach((cell) => {
      const pos = parseCellAddress(cell.address);
      if (!pos) return;
      const colsMap = rowMap.get(pos.row) || new Map<number, XlsxCellData>();
      colsMap.set(pos.col, cell);
      rowMap.set(pos.row, colsMap);
      if (pos.col > detectedMaxCol) detectedMaxCol = pos.col;
    });
  }

  const PAGE_SIZE = 100;
  const serverPag = active.pagination;
  const isServerPaged = Boolean(
    onRequestPage &&
      serverPag &&
      serverPag.row_limit != null &&
      serverPag.total_rows > (serverPag.returned_rows || 0),
  );

  const allRowNumbers = Array.from(rowMap.keys()).sort((a, b) => a - b);
  const totalServerRows = serverPag?.total_rows || allRowNumbers.length;
  const totalPages = isServerPaged
    ? Math.max(1, Math.ceil(totalServerRows / PAGE_SIZE))
    : Math.max(1, Math.ceil(allRowNumbers.length / PAGE_SIZE));
  const safePage = Math.min(rowPage, totalPages - 1);

  const rowNumbers = isServerPaged
    ? allRowNumbers.filter(
        (rn) => rn > safePage * PAGE_SIZE && rn <= (safePage + 1) * PAGE_SIZE,
      )
    : allRowNumbers.slice(safePage * PAGE_SIZE, (safePage + 1) * PAGE_SIZE);

  const goToPage = async (nextPage: number) => {
    const clamped = Math.max(0, Math.min(totalPages - 1, nextPage));
    setRowPage(clamped);
    if (!isServerPaged || !onRequestPage || !serverPag) return;

    const neededStart = clamped * PAGE_SIZE; // 0-based
    const loadedStart = serverPag.row_offset || 0;
    const loadedEnd = loadedStart + (serverPag.returned_rows || 0);
    if (neededStart < loadedStart || neededStart >= loadedEnd) {
      const sName = active.sheet_name || active.name || '';
      setPageLoading(true);
      try {
        await onRequestPage(sName, neededStart, Math.max(PAGE_SIZE * 2, 200));
      } finally {
        setPageLoading(false);
      }
    }
  };

  const maxCol = Math.min(Math.max(detectedMaxCol, 6), 52);
  const { anchors: mergeAnchors, skipped: mergeSkipped } = parseMergedRanges(active.merged_cells);

  return (
    <div className="flex h-full flex-col">
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-3 py-1.5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex min-w-0 flex-1 items-center gap-2">
          <span className="rounded border border-slate-200 bg-white px-2 py-0.5 font-mono text-[11px] font-semibold text-slate-700 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200">
            {selectedCell.addr}
          </span>
          <span className="inline-flex items-center gap-1 text-xs font-semibold text-emerald-700 dark:text-emerald-400">
            <FunctionSquare className="h-3.5 w-3.5" /> fx
          </span>
          <input
            type="text"
            readOnly
            value={
              selectedCell.formula
                ? `${selectedCell.formula.startsWith('=') ? selectedCell.formula : `=${selectedCell.formula}`}  [Hiển thị: ${selectedCell.val}]`
                : selectedCell.val
            }
            placeholder="Nhấp vào một ô bên dưới để xem giá trị hoặc công thức"
            className="flex-1 bg-transparent font-mono text-xs text-slate-700 focus:outline-none dark:text-slate-200"
          />
        </div>

        {totalPages > 1 ? (
          <div className="flex items-center gap-1 text-[11px] text-slate-600 dark:text-slate-300">
            <button
              type="button"
              disabled={safePage === 0 || pageLoading}
              onClick={() => void goToPage(safePage - 1)}
              className="rounded border border-slate-200 bg-white p-1 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800"
              aria-label="Trang trước"
            >
              <ChevronLeft className="h-3 w-3" />
            </button>
            <span className="font-mono">
              {pageLoading
                ? 'Đang nạp...'
                : `Trang ${safePage + 1}/${totalPages} (${totalServerRows} dòng)`}
            </span>
            <button
              type="button"
              disabled={safePage >= totalPages - 1 || pageLoading}
              onClick={() => void goToPage(safePage + 1)}
              className="rounded border border-slate-200 bg-white p-1 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800"
              aria-label="Trang sau"
            >
              <ChevronRight className="h-3 w-3" />
            </button>
          </div>
        ) : null}
      </div>

      <div className="flex-1 overflow-auto bg-white dark:bg-slate-950">
        <table className="min-w-full border-collapse text-xs">
          <thead className="sticky top-0 z-10 bg-slate-100 dark:bg-slate-900">
            <tr>
              <th className="w-10 border border-slate-200 px-2 py-1 text-center font-mono text-[10px] text-slate-500 dark:border-slate-800">
                #
              </th>
              {Array.from({ length: maxCol }, (_, i) => colNumberToLetters(i + 1)).map((colName) => (
                <th
                  key={colName}
                  className="min-w-[90px] border border-slate-200 px-2 py-1 text-center font-mono text-[11px] font-semibold text-slate-600 dark:border-slate-800 dark:text-slate-300"
                >
                  {colName}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rowNumbers.map((rowNum) => {
              const cellMap = rowMap.get(rowNum) || new Map<number, XlsxCellData>();

              return (
                <tr key={rowNum} className="hover:bg-slate-50/80 dark:hover:bg-slate-900/50">
                  <td className="border border-slate-200 bg-slate-50 px-2 py-1 text-center font-mono text-[10px] text-slate-500 dark:border-slate-800 dark:bg-slate-900">
                    {rowNum}
                  </td>
                  {Array.from({ length: maxCol }, (_, idx) => {
                    const colIdx = idx + 1;
                    const coordKey = `${rowNum}:${colIdx}`;
                    if (mergeSkipped.has(coordKey)) return null;
                    const span = mergeAnchors.get(coordKey);

                    const cell = cellMap.get(colIdx);
                    const rawVal = cell?.formatted_value ?? cell?.value;
                    const val = rawVal !== null && rawVal !== undefined ? String(rawVal) : '';
                    const formula = cell?.formula || '';
                    const addr = cell?.address || `${colNumberToLetters(colIdx)}${rowNum}`;
                    const isSelected = selectedCell.addr === addr;
                    const isBold = Boolean(cell?.format?.bold ?? cell?.bold);
                    const isItalic = Boolean(cell?.format?.italic ?? cell?.italic);
                    const cellFont = cell?.format?.font_name;
                    const cellSize = cell?.format?.font_size;
                    const fontColor = normalizeHexColor(cell?.format?.font_color ?? cell?.font_color);
                    const fillColor = normalizeHexColor(cell?.format?.fill_color ?? cell?.fill_color);

                    return (
                      <td
                        key={colIdx}
                        colSpan={span && span.colSpan > 1 ? span.colSpan : undefined}
                        rowSpan={span && span.rowSpan > 1 ? span.rowSpan : undefined}
                        onClick={() => setSelectedCell({ addr, formula, val })}
                        style={{
                          fontFamily: cellFont ? resolveWebFontStack(cellFont) : undefined,
                          fontSize: cellSize
                            ? `${Math.min(15, Math.max(10, Math.round(cellSize * 1.1)))}px`
                            : undefined,
                          fontWeight: isBold ? 700 : undefined,
                          fontStyle: isItalic ? 'italic' : undefined,
                          color: fontColor,
                          backgroundColor: fillColor,
                          textAlign: cell?.alignment?.toLowerCase() as 'left' | 'center' | 'right' | undefined,
                        }}
                        className={`cursor-cell border border-slate-200 px-2 py-1 text-slate-800 dark:border-slate-800 dark:text-slate-200 ${
                          isSelected ? 'ring-2 ring-inset ring-emerald-500' : ''
                        } ${formula ? 'underline decoration-emerald-400/60 decoration-dotted' : ''}`}
                      >
                        {val}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      <div className="flex flex-wrap items-center gap-1 border-t border-slate-200 bg-slate-50 px-2 py-1.5 dark:border-slate-800 dark:bg-slate-900">
        {sheets.map((s, idx) => (
          <button
            key={idx}
            type="button"
            onClick={() => {
              setSheetIdx(idx);
              setRowPage(0);
              const sName = s.sheet_name || s.name || '';
              if (onRequestPage && sName && (!s.cells || s.cells.length === 0) && !s.rows?.length) {
                void onRequestPage(sName, 0, 200);
              }
            }}
            className={`inline-flex items-center gap-1 rounded px-2.5 py-1 text-xs font-medium transition-colors ${
              idx === sheetIdx
                ? 'bg-emerald-600 text-white shadow-subtle'
                : 'bg-white text-slate-600 hover:bg-slate-200/70 dark:bg-slate-800 dark:text-slate-300'
            }`}
          >
            <Table2 className="h-3 w-3" />
            <span>{s.sheet_name || s.name || `Sheet ${idx + 1}`}</span>
          </button>
        ))}
      </div>
    </div>
  );
}
