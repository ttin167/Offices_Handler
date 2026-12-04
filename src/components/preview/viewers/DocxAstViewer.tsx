import type { CSSProperties } from 'react';
import { Image as ImageIcon } from 'lucide-react';
import type { DocxBodyElement, DocxRun, DocxSnapshot, DocxTableCell } from '../../../types/api';
import { isMonospaceFont, normalizeHexColor, resolveWebFontStack } from './previewUtils';

function extractDocxTableRows(elem: DocxBodyElement): DocxTableCell[][] {
  if (Array.isArray(elem.cells)) {
    return elem.cells.filter((r): r is DocxTableCell[] => Array.isArray(r));
  }
  if (Array.isArray(elem.rows)) {
    return elem.rows.map((r) => (Array.isArray(r) ? r : r.cells || []));
  }
  return [];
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
          fontFamily: r.font_name
            ? resolveWebFontStack(r.font_name)
            : effFont
              ? resolveWebFontStack(effFont)
              : undefined,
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

export function DocxAstViewer({ snapshot }: { snapshot: DocxSnapshot }) {
  const body = Array.isArray(snapshot.body) ? snapshot.body : [];
  const docFont = snapshot.default_font || 'Calibri';
  const docSizePt = snapshot.default_size_pt || 11;
  const sec0 =
    Array.isArray(snapshot.sections) && snapshot.sections.length > 0 ? snapshot.sections[0] : undefined;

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
