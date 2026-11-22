import { useEffect, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  Code2,
  Download,
  Eye,
  FileText,
  FunctionSquare,
  Image as ImageIcon,
  Presentation,
  RotateCcw,
  Table2,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { apiPost, buildPreviewUrl } from '../../services/api';
import type { CSSProperties } from 'react';
import type {
  DocxBodyElement,
  DocxRun,
  DocxSnapshot,
  DocxTableCell,
  XlsxCellData,
  XlsxSnapshot,
} from '../../types/api';

export interface PreviewTarget {
  filePath?: string;
  filename: string;
  ext: string;
  previewUrl?: string;
  downloadUrl?: string;
}

function ShimmerSkeleton({ isGrid }: { isGrid: boolean }) {
  return (
    <div className="space-y-3 p-5">
      <div className="flex items-center justify-between">
        <div className="shimmer-bar h-5 w-48 rounded" />
        <div className="shimmer-bar h-5 w-16 rounded" />
      </div>
      {isGrid ? (
        <div className="space-y-2 pt-2">
          <div className="shimmer-bar h-8 w-full rounded" />
          <div className="shimmer-bar h-7 w-full rounded" />
          <div className="shimmer-bar h-7 w-full rounded" />
          <div className="shimmer-bar h-7 w-5/6 rounded" />
        </div>
      ) : (
        <div className="space-y-2.5 pt-2">
          <div className="shimmer-bar h-4 w-11/12 rounded" />
          <div className="shimmer-bar h-4 w-3/4 rounded" />
          <div className="shimmer-bar h-4 w-full rounded" />
          <div className="shimmer-bar h-28 w-full rounded-lg" />
          <div className="shimmer-bar h-4 w-5/6 rounded" />
        </div>
      )}
      <p className="text-center text-xs text-slate-400">Đang nạp bản xem trước nội bộ...</p>
    </div>
  );
}

function colNumberToLetters(col: number): string {
  let c = col;
  let letters = '';
  while (c > 0) {
    const mod = (c - 1) % 26;
    letters = String.fromCharCode(65 + mod) + letters;
    c = Math.floor((c - mod) / 26);
  }
  return letters || 'A';
}

function colLettersToNumber(letters: string): number {
  let num = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    num = num * 26 + (upper.charCodeAt(i) - 64);
  }
  return num || 1;
}

function parseCellAddress(addr?: string): { row: number; col: number } | null {
  if (!addr) return null;
  const match = /^([A-Z]+)(\d+)$/i.exec(addr.trim());
  if (!match) return null;
  return {
    col: colLettersToNumber(match[1]),
    row: Number.parseInt(match[2], 10),
  };
}

function normalizeHexColor(c?: string | null): string | undefined {
  if (!c) return undefined;
  const s = c.trim();
  if (!s || s === 'auto' || s === 'none' || s === 'transparent') return undefined;
  return s.startsWith('#') ? s : `#${s}`;
}

function extractDocxTableRows(elem: DocxBodyElement): DocxTableCell[][] {
  if (Array.isArray(elem.cells)) {
    return elem.cells.filter((r): r is DocxTableCell[] => Array.isArray(r));
  }
  if (Array.isArray(elem.rows)) {
    return elem.rows.map((r) => (Array.isArray(r) ? r : r.cells || []));
  }
  return [];
}

const MONOSPACE_FONTS = new Set([
  'consolas',
  'courier new',
  'monospace',
  'cascadia code',
  'fira code',
  'jetbrains mono',
]);

function isMonospaceFont(fontName?: string | null): boolean {
  if (!fontName) return false;
  return MONOSPACE_FONTS.has(fontName.trim().toLowerCase());
}

function resolveWebFontStack(fontName?: string | null): string {
  const clean = (fontName || '').trim();
  const lower = clean.toLowerCase();
  if (!clean) {
    return "'Calibri', 'Segoe UI', system-ui, sans-serif";
  }
  if (isMonospaceFont(clean)) {
    return `'${clean}', 'Cascadia Code', Consolas, monospace`;
  }
  if (lower.includes('times') || lower.includes('georgia') || lower.includes('serif')) {
    return `'${clean}', Georgia, 'Times New Roman', serif`;
  }
  return `'${clean}', 'Segoe UI', system-ui, sans-serif`;
}

function renderFormattedRuns(
  runs: DocxRun[] | undefined,
  fallbackText?: string,
  inheritFont?: string | null,
) {
  if (!runs || runs.length === 0) {
    return fallbackText || '';
  }
  return runs.map((r, rIdx) => {
    const effFont = r.font_name || inheritFont;
    const mono = isMonospaceFont(r.font_name);
    const pt = r.font_size_pt ?? r.font_size;
    const pxSize = pt && pt > 0 ? Math.min(28, Math.max(10, Math.round(pt * 1.25))) : undefined;
    const decos: string[] = [];
    if (r.underline) decos.push('underline');
    if (r.strike) decos.push('line-through');

    return (
      <span
        key={rIdx}
        style={{
          fontFamily: r.font_name ? resolveWebFontStack(r.font_name) : effFont ? resolveWebFontStack(effFont) : undefined,
          fontSize: pxSize ? `${pxSize}px` : undefined,
          fontWeight: r.bold ? 700 : undefined,
          fontStyle: r.italic ? 'italic' : undefined,
          textDecoration: decos.length ? decos.join(' ') : undefined,
          color: normalizeHexColor(r.font_color || r.color),
        }}
        className={
          mono
            ? 'rounded bg-slate-100 px-1 py-0.5 text-[0.92em] text-slate-900 dark:bg-slate-800 dark:text-slate-100'
            : undefined
        }
      >
        {r.text || ''}
      </span>
    );
  });
}

function detectPageFormatLabel(widthCm?: number | null, heightCm?: number | null): string {
  if (!widthCm || !heightCm) return 'A4';
  const minSide = Math.min(widthCm, heightCm);
  const maxSide = Math.max(widthCm, heightCm);
  const orient = widthCm > heightCm ? ' Ngang' : '';
  if (Math.abs(minSide - 21.0) < 0.5 && Math.abs(maxSide - 29.7) < 0.6) {
    return `A4${orient}`;
  }
  if (Math.abs(minSide - 21.59) < 0.5 && Math.abs(maxSide - 27.94) < 0.6) {
    return `Letter${orient}`;
  }
  return `${widthCm.toFixed(1)}×${heightCm.toFixed(1)} cm`;
}

function cmToPreviewPx(cmVal: number | null | undefined, fallbackPx: number): number {
  if (!cmVal || cmVal <= 0) return fallbackPx;
  return Math.round(Math.min(92, Math.max(20, cmVal * 26)));
}

function DocxAstView({ snapshot }: { snapshot: DocxSnapshot }) {
  const body = Array.isArray(snapshot.body) ? snapshot.body : [];
  const docFont = snapshot.default_font || 'Calibri';
  const docSizePt = snapshot.default_size_pt || 11;
  const sec0 = Array.isArray(snapshot.sections) && snapshot.sections.length > 0 ? snapshot.sections[0] : undefined;

  if (!body.length) {
    return (
      <div className="p-8 text-center text-xs text-slate-500">
        Tài liệu Word không có nội dung văn bản phần thân.
      </div>
    );
  }

  const pageLabel = detectPageFormatLabel(sec0?.page_width_cm, sec0?.page_height_cm);
  const paperStyle: CSSProperties = {
    fontFamily: resolveWebFontStack(docFont),
    fontSize: `${Math.min(18, Math.max(12, Math.round(docSizePt * 1.25)))}px`,
    paddingTop: `${cmToPreviewPx(sec0?.margin_top_cm, 44)}px`,
    paddingBottom: `${cmToPreviewPx(sec0?.margin_bottom_cm, 44)}px`,
    paddingLeft: `${cmToPreviewPx(sec0?.margin_left_cm, 52)}px`,
    paddingRight: `${cmToPreviewPx(sec0?.margin_right_cm, 42)}px`,
  };

  return (
    <div className="space-y-2.5 p-4">
      <div className="mx-auto flex max-w-[794px] flex-wrap items-center justify-between gap-2 px-1 text-[11px] text-slate-500 dark:text-slate-400">
        <span>
          Khổ giấy: <strong className="font-semibold text-slate-700 dark:text-slate-200">{pageLabel}</strong>
          {sec0?.margin_left_cm && sec0?.margin_right_cm
            ? ` · Lề ${sec0.margin_left_cm.toFixed(1)}/${sec0.margin_right_cm.toFixed(1)} cm`
            : ''}
        </span>
        <span>
          Phông chủ đạo:{' '}
          <strong className="font-semibold text-slate-700 dark:text-slate-200">
            {docFont} {docSizePt}pt
          </strong>
        </span>
      </div>

      <div className="docx-paper-sheet space-y-2 leading-relaxed" style={paperStyle}>
        {sec0?.header_text ? (
          <div className="mb-4 border-b border-slate-200 pb-2 text-right text-[11px] italic text-slate-400 dark:border-slate-800">
            {sec0.header_text}
          </div>
        ) : null}

        {body.map((elem, idx) => {
          if (elem.type === 'image') {
            if (elem.data_uri) {
              return (
                <figure key={idx} className="my-3 flex flex-col items-center gap-1.5">
                  <img
                    src={elem.data_uri}
                    alt={elem.alt_text || elem.image_name || 'Hình ảnh trong tài liệu'}
                    className="max-h-[380px] max-w-full rounded border border-slate-200 bg-white object-contain shadow-sm dark:border-slate-700"
                  />
                  {(elem.alt_text || elem.image_name || (elem.width_cm && elem.height_cm)) ? (
                    <figcaption className="text-[11px] italic text-slate-500">
                      {elem.alt_text || elem.image_name || 'Hình ảnh nhúng'}
                      {elem.width_cm && elem.height_cm ? ` (${elem.width_cm} × ${elem.height_cm} cm)` : ''}
                    </figcaption>
                  ) : null}
                </figure>
              );
            }
            return (
              <div
                key={idx}
                className="my-2 inline-flex items-center gap-2 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-xs text-slate-600 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-300"
              >
                <ImageIcon className="h-4 w-4 shrink-0 text-blue-600 dark:text-blue-400" />
                <span>
                  {elem.image_name || elem.alt_text || 'Hình ảnh nhúng'}
                  {elem.width_cm && elem.height_cm ? ` (${elem.width_cm} × ${elem.height_cm} cm)` : ''}
                </span>
              </div>
            );
          }

          if (elem.type === 'table') {
            const rows = extractDocxTableRows(elem);
            return (
              <div key={idx} className="my-3 overflow-x-auto">
                <table className="w-full border-collapse border border-slate-300 text-[12px] dark:border-slate-700">
                  <tbody>
                    {rows.map((rowCells, rIdx) => {
                      let remainingSkip = 0;
                      return (
                        <tr key={rIdx}>
                          {rowCells.map((cell, cIdx) => {
                            if (
                              remainingSkip > 0 &&
                              cIdx > 0 &&
                              cell.colspan === rowCells[cIdx - 1]?.colspan &&
                              cell.text === rowCells[cIdx - 1]?.text
                            ) {
                              remainingSkip -= 1;
                              return null;
                            }
                            if ((cell.colspan || 1) > 1) {
                              remainingSkip = (cell.colspan || 1) - 1;
                            }
                            if (cell.rowspan === 0) {
                              return null;
                            }

                            const isHeader = Boolean(cell.is_header) || (rIdx === 0 && Boolean(elem.has_header));
                            const Tag = isHeader ? 'th' : 'td';
                            const bgColor = normalizeHexColor(cell.fill_color || cell.shading);
                            const paras =
                              Array.isArray(cell.paragraphs) && cell.paragraphs.length > 0
                                ? cell.paragraphs
                                : cell.text
                                  ? [{ text: cell.text }]
                                  : [{ text: '' }];

                            return (
                              <Tag
                                key={cIdx}
                                colSpan={(cell.colspan || 1) > 1 ? cell.colspan : undefined}
                                rowSpan={(cell.rowspan || 1) > 1 ? cell.rowspan : undefined}
                                style={{
                                  backgroundColor: bgColor,
                                  verticalAlign: cell.vertical_alignment?.toLowerCase() || 'middle',
                                }}
                                className={`border border-slate-300 px-2.5 py-1.5 text-left dark:border-slate-700 ${
                                  isHeader && !bgColor ? 'bg-slate-100 font-semibold dark:bg-slate-800' : ''
                                }`}
                              >
                                {paras.map((p, pIdx) => (
                                  <div key={pIdx}>{renderFormattedRuns(p.runs, p.text, docFont)}</div>
                                ))}
                              </Tag>
                            );
                          })}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            );
          }

          const styleName = (elem.style_name || '').toLowerCase();
          const rawAlign = (elem.alignment || 'left').toLowerCase();
          const align = (rawAlign === 'distribute' ? 'justify' : rawAlign) as
            | 'left'
            | 'center'
            | 'right'
            | 'justify';
          const runs = Array.isArray(elem.runs) ? elem.runs : [];

          let className = 'text-slate-800 dark:text-slate-200';
          if (styleName.includes('heading 1') || styleName === 'title') {
            className = 'text-lg font-bold text-slate-950 dark:text-white pt-2';
          } else if (styleName.includes('heading 2')) {
            className = 'text-base font-bold text-slate-900 dark:text-slate-100 pt-1.5';
          } else if (styleName.includes('heading 3')) {
            className = 'text-sm font-semibold text-slate-900 dark:text-slate-100 pt-1';
          }

          return (
            <p key={idx} className={className} style={{ textAlign: align }}>
              {renderFormattedRuns(runs, '', docFont)}
            </p>
          );
        })}

        {sec0?.footer_text ? (
          <div className="mt-6 border-t border-slate-200 pt-2 text-center text-[11px] text-slate-400 dark:border-slate-800">
            {sec0.footer_text}
          </div>
        ) : null}
      </div>
    </div>
  );
}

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

function XlsxGridView({ snapshot }: { snapshot: XlsxSnapshot }) {
  const sheets = Array.isArray(snapshot.sheets) ? snapshot.sheets : [];
  const [sheetIdx, setSheetIdx] = useState(0);
  const [rowPage, setRowPage] = useState(0);
  const [selectedCell, setSelectedCell] = useState<{ addr: string; formula: string; val: string }>({
    addr: 'A1',
    formula: '',
    val: '',
  });

  if (!sheets.length) {
    return (
      <div className="p-8 text-center text-xs text-slate-500">
        Bảng tính Excel chưa có dữ liệu sheet để hiển thị.
      </div>
    );
  }

  const active = sheets[sheetIdx] || sheets[0];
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
  const allRowNumbers = Array.from(rowMap.keys()).sort((a, b) => a - b);
  const totalPages = Math.max(1, Math.ceil(allRowNumbers.length / PAGE_SIZE));
  const safePage = Math.min(rowPage, totalPages - 1);
  const rowNumbers = allRowNumbers.slice(safePage * PAGE_SIZE, (safePage + 1) * PAGE_SIZE);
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
              disabled={safePage === 0}
              onClick={() => setRowPage((p) => Math.max(0, p - 1))}
              className="rounded border border-slate-200 bg-white p-1 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800"
              aria-label="Trang trước"
            >
              <ChevronLeft className="h-3 w-3" />
            </button>
            <span className="font-mono">
              Trang {safePage + 1}/{totalPages} ({allRowNumbers.length} dòng)
            </span>
            <button
              type="button"
              disabled={safePage >= totalPages - 1}
              onClick={() => setRowPage((p) => Math.min(totalPages - 1, p + 1))}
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
                          fontSize: cellSize ? `${Math.min(15, Math.max(10, Math.round(cellSize * 1.1)))}px` : undefined,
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
            }}
            className={`inline-flex items-center gap-1 rounded px-2.5 py-1 text-xs font-medium ${
              idx === sheetIdx
                ? 'bg-emerald-600 text-white'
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

function renderInlineMarkdown(text: string): React.ReactNode[] {
  const parts = text.split(/(`[^`]+`|\*\*[^*]+\*\*)/g);
  return parts.map((part, idx) => {
    if (part.startsWith('`') && part.endsWith('`') && part.length >= 2) {
      return (
        <code key={idx} className="rounded bg-slate-100 px-1 py-0.5 font-mono text-[11px] text-indigo-700 dark:bg-slate-800 dark:text-indigo-300">
          {part.slice(1, -1)}
        </code>
      );
    }
    if (part.startsWith('**') && part.endsWith('**') && part.length >= 4) {
      return <strong key={idx}>{part.slice(2, -2)}</strong>;
    }
    return <span key={idx}>{part}</span>;
  });
}

function MarkdownRichView({ content }: { content: string }) {
  const lines = content.split(/\r?\n/);
  const blocks: React.ReactNode[] = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i];
    if (line.trim().startsWith('```')) {
      const codeLines: string[] = [];
      i++;
      while (i < lines.length && !lines[i].trim().startsWith('```')) {
        codeLines.push(lines[i]);
        i++;
      }
      blocks.push(
        <pre key={`code-${i}`} className="my-2 overflow-x-auto rounded-lg bg-slate-900 p-3 font-mono text-[11px] text-slate-100">
          {codeLines.join('\n')}
        </pre>
      );
      i++;
      continue;
    }

    if (line.trim().startsWith('|') && i + 1 < lines.length && /^\s*\|?[\s:|-]+\|/.test(lines[i + 1])) {
      const headers = line.split('|').map((s) => s.trim()).filter(Boolean);
      i += 2;
      const bodyRows: string[][] = [];
      while (i < lines.length && lines[i].trim().startsWith('|')) {
        bodyRows.push(lines[i].split('|').map((s) => s.trim()).filter(Boolean));
        i++;
      }
      blocks.push(
        <div key={`tbl-${i}`} className="my-2 overflow-x-auto">
          <table className="w-full border-collapse border border-slate-300 text-xs dark:border-slate-700">
            <thead className="bg-slate-100 dark:bg-slate-800">
              <tr>
                {headers.map((h, hi) => (
                  <th key={hi} className="border border-slate-300 px-2 py-1 text-left font-semibold dark:border-slate-700">
                    {renderInlineMarkdown(h)}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {bodyRows.map((row, ri) => (
                <tr key={ri}>
                  {headers.map((_, ci) => (
                    <td key={ci} className="border border-slate-300 px-2 py-1 dark:border-slate-700">
                      {renderInlineMarkdown(row[ci] ?? '')}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      );
      continue;
    }

    const headingMatch = /^(#{1,4})\s+(.*)$/.exec(line.trim());
    if (headingMatch) {
      const level = headingMatch[1].length;
      const cls =
        level === 1
          ? 'mt-4 mb-2 text-lg font-bold border-b border-slate-200 pb-1 dark:border-slate-800'
          : level === 2
          ? 'mt-3 mb-1.5 text-base font-bold'
          : 'mt-2.5 mb-1 text-sm font-semibold';
      blocks.push(<div key={`h-${i}`} className={cls}>{renderInlineMarkdown(headingMatch[2])}</div>);
      i++;
      continue;
    }

    if (/^\s*[-*]\s+/.test(line)) {
      const items: string[] = [];
      while (i < lines.length && /^\s*[-*]\s+/.test(lines[i])) {
        items.push(lines[i].replace(/^\s*[-*]\s+/, ''));
        i++;
      }
      blocks.push(
        <ul key={`ul-${i}`} className="my-1.5 list-disc space-y-0.5 pl-5 text-xs">
          {items.map((it, idx) => (
            <li key={idx}>{renderInlineMarkdown(it)}</li>
          ))}
        </ul>
      );
      continue;
    }

    if (!line.trim()) {
      i++;
      continue;
    }

    blocks.push(
      <p key={`p-${i}`} className="my-1.5 text-xs leading-relaxed">
        {renderInlineMarkdown(line)}
      </p>
    );
    i++;
  }

  return <div className="mx-auto max-w-3xl bg-white p-6 text-slate-800 dark:bg-slate-900 dark:text-slate-100">{blocks}</div>;
}

export function InlinePreviewPane({
  target,
  emptyTitle = 'Khung xem trước trực tiếp',
  emptyDescription = 'Chọn tệp ở cột bên trái hoặc chạy công cụ để xem nội dung PDF, Word, Excel, Ảnh ngay tại đây.',
}: {
  target: PreviewTarget | null;
  emptyTitle?: string;
  emptyDescription?: string;
}) {
  const [loading, setLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [docxData, setDocxData] = useState<DocxSnapshot | null>(null);
  const [xlsxData, setXlsxData] = useState<XlsxSnapshot | null>(null);
  const [textContent, setTextContent] = useState<string | null>(null);
  const [pptxSlides, setPptxSlides] = useState<Array<{ slide_number?: number; url?: string; filename?: string }>>([]);
  const [mdRawMode, setMdRawMode] = useState(false);
  const [zoom, setZoom] = useState(1);

  const ext = target?.ext.toLowerCase().replace('.', '') || '';

  useEffect(() => {
    let cancelled = false;
    setErrorMsg(null);
    setDocxData(null);
    setXlsxData(null);
    setTextContent(null);
    setPptxSlides([]);
    setMdRawMode(false);
    setZoom(1);

    if (!target) return;

    const loadPreview = async () => {
      if (ext === 'docx') {
        setLoading(true);
        try {
          const payload = target.filePath
            ? { filepath: target.filePath }
            : { filename: target.filename };
          const res = await apiPost<{ snapshot?: DocxSnapshot } & DocxSnapshot>('/api/docx/read', payload);
          if (!cancelled) setDocxData(res.snapshot || res);
        } catch (err) {
          if (!cancelled) setErrorMsg(err instanceof Error ? err.message : String(err));
        } finally {
          if (!cancelled) setLoading(false);
        }
      } else if (ext === 'xlsx' || ext === 'xls' || ext === 'xlsm') {
        setLoading(true);
        try {
          const payload = target.filePath
            ? { filepath: target.filePath }
            : { filename: target.filename };
          const res = await apiPost<{ snapshot?: XlsxSnapshot } & XlsxSnapshot>('/api/xlsx/read', payload);
          if (!cancelled) setXlsxData(res.snapshot || res);
        } catch (err) {
          if (!cancelled) setErrorMsg(err instanceof Error ? err.message : String(err));
        } finally {
          if (!cancelled) setLoading(false);
        }
      } else if (ext === 'pptx') {
        setLoading(true);
        try {
          const payload = target.filePath
            ? { pptx_path: target.filePath, slides: 'all' }
            : { filename: target.filename, slides: 'all' };
          const res = await apiPost<{ previews?: Array<{ slide_number?: number; url?: string; filename?: string }> }>(
            '/api/pptx/preview',
            payload
          );
          if (!cancelled) setPptxSlides(res.previews || []);
        } catch {
          if (!cancelled) setPptxSlides([]);
        } finally {
          if (!cancelled) setLoading(false);
        }
      } else if (['md', 'txt', 'json', 'csv', 'mmd', 'puml', 'xml', 'drawio', 'py', 'sql', 'prisma'].includes(ext)) {
        const url = target.previewUrl || buildPreviewUrl(target.filename);
        setLoading(true);
        try {
          const r = await fetch(url);
          if (!r.ok) throw new Error('Không thể đọc nội dung tệp văn bản.');
          const txt = await r.text();
          if (!cancelled) setTextContent(txt.slice(0, 60000));
        } catch (err) {
          if (!cancelled) setErrorMsg(err instanceof Error ? err.message : String(err));
        } finally {
          if (!cancelled) setLoading(false);
        }
      }
    };

    void loadPreview();
    return () => {
      cancelled = true;
    };
  }, [target?.filePath, target?.filename, ext, target?.previewUrl]);

  if (!target) {
    return (
      <div className="flex h-[520px] flex-col items-center justify-center rounded-xl border border-slate-200 bg-white p-8 text-center dark:border-slate-800 dark:bg-slate-900">
        <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-full bg-slate-100 text-slate-400 dark:bg-slate-800">
          <Eye className="h-5 w-5" />
        </div>
        <h4 className="text-sm font-semibold text-slate-800 dark:text-slate-100">{emptyTitle}</h4>
        <p className="mt-1 max-w-sm text-xs text-slate-500 dark:text-slate-400">{emptyDescription}</p>
      </div>
    );
  }

  const previewUrl = target.previewUrl || buildPreviewUrl(target.filename);
  const isImage = ['png', 'jpg', 'jpeg', 'svg', 'webp', 'gif'].includes(ext);

  return (
    <div className="flex h-[560px] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-card dark:border-slate-800 dark:bg-slate-900">
      <div className="flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/80 px-3.5 py-2 dark:border-slate-800 dark:bg-slate-950/60">
        <div className="flex min-w-0 items-center gap-2">
          <FileText className="h-4 w-4 shrink-0 text-slate-400" />
          <span className="truncate text-xs font-semibold text-slate-800 dark:text-slate-100">
            {target.filename}
          </span>
          <span className="rounded bg-slate-200/80 px-1.5 py-0.5 font-mono text-[10px] font-semibold uppercase text-slate-700 dark:bg-slate-800 dark:text-slate-300">
            {ext}
          </span>
        </div>

        {ext === 'md' && textContent !== null && (
          <button
            type="button"
            onClick={() => setMdRawMode((m) => !m)}
            className="inline-flex items-center gap-1 rounded border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-300"
          >
            {mdRawMode ? <Eye className="h-3 w-3" /> : <Code2 className="h-3 w-3" />}
            <span>{mdRawMode ? 'Xem định dạng' : 'Mã nguồn MD'}</span>
          </button>
        )}

        {(isImage || ext === 'docx') && (
          <div className="flex items-center gap-1 shrink-0">
            <button
              type="button"
              onClick={() => setZoom((z) => Math.max(0.6, +(z - 0.1).toFixed(1)))}
              className="rounded p-1 text-slate-500 hover:bg-slate-200/60 dark:hover:bg-slate-800"
              title="Thu nhỏ"
            >
              <ZoomOut className="h-3.5 w-3.5" />
            </button>
            <span className="w-10 text-center font-mono text-[11px] text-slate-600 dark:text-slate-300">
              {Math.round(zoom * 100)}%
            </span>
            <button
              type="button"
              onClick={() => setZoom((z) => Math.min(1.8, +(z + 0.1).toFixed(1)))}
              className="rounded p-1 text-slate-500 hover:bg-slate-200/60 dark:hover:bg-slate-800"
              title="Phóng to"
            >
              <ZoomIn className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={() => setZoom(1)}
              className="rounded p-1 text-slate-500 hover:bg-slate-200/60 dark:hover:bg-slate-800"
              title="Đặt lại 100%"
            >
              <RotateCcw className="h-3.5 w-3.5" />
            </button>
          </div>
        )}
      </div>

      <div className="flex-1 overflow-auto bg-slate-100/70 dark:bg-slate-950">
        {loading ? (
          <ShimmerSkeleton isGrid={['xlsx', 'xls', 'xlsm'].includes(ext)} />
        ) : errorMsg ? (
          <div className="flex h-full flex-col items-center justify-center p-6 text-center">
            <p className="text-xs font-medium text-red-600 dark:text-red-400">{errorMsg}</p>
            {target.downloadUrl ? (
              <a
                href={target.downloadUrl}
                download={target.filename}
                className="mt-3 inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
              >
                <Download className="h-3.5 w-3.5" />
                Tải tệp xuống
              </a>
            ) : null}
          </div>
        ) : ext === 'pdf' ? (
          <iframe
            src={`${previewUrl}#toolbar=1&navpanes=0`}
            title={`Xem trước ${target.filename}`}
            className="h-full w-full border-0 bg-white"
          />
        ) : ext === 'docx' && docxData ? (
          <div style={{ zoom } as CSSProperties}>
            <DocxAstView snapshot={docxData} />
          </div>
        ) : ['xlsx', 'xls', 'xlsm'].includes(ext) && xlsxData ? (
          <XlsxGridView snapshot={xlsxData} />
        ) : isImage ? (
          <div className="flex min-h-full items-center justify-center p-4">
            <img
              src={previewUrl}
              alt={target.filename}
              style={
                zoom === 1
                  ? undefined
                  : { width: `${Math.round(zoom * 100)}%`, maxWidth: 'none', maxHeight: 'none' }
              }
              className="max-h-full max-w-full rounded-lg border border-slate-200 bg-white shadow-subtle transition-all dark:border-slate-800"
            />
          </div>
        ) : ext === 'html' || ext === 'htm' ? (
          <iframe
            sandbox=""
            src={previewUrl}
            title={`Xem trước HTML ${target.filename}`}
            className="h-full w-full border-0 bg-white"
          />
        ) : ext === 'pptx' && pptxSlides.length > 0 ? (
          <div className="space-y-3 p-4">
            <div className="flex items-center gap-1.5 text-xs font-medium text-slate-600 dark:text-slate-300">
              <Presentation className="h-3.5 w-3.5 text-orange-500" />
              <span>Xem trước {pptxSlides.length} slides</span>
            </div>
            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
              {pptxSlides.map((sl, sIdx) => {
                const imgSrc = sl.url || (sl.filename ? buildPreviewUrl(sl.filename) : '');
                if (!imgSrc) return null;
                return (
                  <div
                    key={sIdx}
                    className="overflow-hidden rounded-lg border border-slate-200 bg-white shadow-sm dark:border-slate-800 dark:bg-slate-900"
                  >
                    <div className="border-b border-slate-100 px-2.5 py-1 text-[10px] font-medium text-slate-500 dark:border-slate-800">
                      Slide {sl.slide_number ?? sIdx + 1}
                    </div>
                    <img src={imgSrc} alt={`Slide ${sl.slide_number ?? sIdx + 1}`} className="w-full object-contain" />
                  </div>
                );
              })}
            </div>
          </div>
        ) : textContent !== null ? (
          ext === 'md' && !mdRawMode ? (
            <MarkdownRichView content={textContent} />
          ) : (
            <pre className="whitespace-pre-wrap break-words p-4 font-mono text-xs leading-5 text-slate-800 dark:text-slate-200">
              {textContent}
            </pre>
          )
        ) : (
          <div className="flex h-full flex-col items-center justify-center p-6 text-center">
            <p className="text-xs text-slate-500">
              Định dạng <span className="font-mono font-semibold uppercase">.{ext}</span> sẵn sàng để tải xuống.
            </p>
            {target.downloadUrl ? (
              <a
                href={target.downloadUrl}
                download={target.filename}
                className="mt-3 inline-flex items-center gap-1.5 rounded-lg bg-slate-900 px-3.5 py-2 text-xs font-medium text-white hover:bg-slate-800 dark:bg-slate-100 dark:text-slate-900"
              >
                <Download className="h-3.5 w-3.5" />
                Tải xuống {target.filename}
              </a>
            ) : null}
          </div>
        )}
      </div>
    </div>
  );
}
