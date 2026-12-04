import React, { useEffect, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight, Crosshair, Loader2 } from 'lucide-react';
import type { SelectedFileInfo } from '../../components/ui';
import { apiPost } from '../../services/api';

interface PreviewPageItem {
  page?: number;
  page_num?: number;
  thumbnail_url?: string;
  preview_url?: string;
}

const PRESET_COORDS: Array<{ id: string; label: string; x: number; y: number }> = [
  { id: 'top_right', label: 'Trên phải', x: 0.78, y: 0.12 },
  { id: 'top_left', label: 'Trên trái', x: 0.22, y: 0.12 },
  { id: 'center', label: 'Giữa trang', x: 0.5, y: 0.5 },
  { id: 'bottom_left', label: 'Dưới trái', x: 0.22, y: 0.84 },
  { id: 'bottom_right', label: 'Dưới phải', x: 0.78, y: 0.84 },
];

const BADGE_TONE_CLASS: Record<string, string> = {
  red: 'border-red-600 bg-red-50/90 text-red-700',
  blue: 'border-blue-600 bg-blue-50/90 text-blue-700',
  green: 'border-emerald-600 bg-emerald-50/90 text-emerald-700',
  slate: 'border-slate-600 bg-slate-100/90 text-slate-800',
};

export function PdfVisualPlacementPicker({
  pdfFile,
  xPct,
  yPct,
  onChangeCoords,
  badgeLabel = 'MỘC / CHỮ KÝ',
  colorTone = 'red',
  angleDeg = 0,
  widthPct = 26,
}: {
  pdfFile: SelectedFileInfo | null;
  xPct: number;
  yPct: number;
  onChangeCoords: (x: number, y: number, presetHint?: string) => void;
  badgeLabel?: string;
  colorTone?: string;
  angleDeg?: number;
  widthPct?: number;
}) {
  const [pages, setPages] = useState<string[]>([]);
  const [pageIdx, setPageIdx] = useState(0);
  const [loading, setLoading] = useState(false);
  const [dragging, setDragging] = useState(false);
  const boxRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!pdfFile?.filePath) {
      setPages([]);
      setPageIdx(0);
      return;
    }

    let cancelled = false;
    setLoading(true);
    apiPost<{ pages?: PreviewPageItem[] }>('/api/pdf/pages/preview', {
      file_path: pdfFile.filePath,
      max_pages: 25,
      dpi: 110,
    })
      .then((res) => {
        if (cancelled) return;
        const urls = (res.pages || [])
          .map((p) => p.thumbnail_url || p.preview_url || '')
          .filter(Boolean);
        setPages(urls);
        setPageIdx(0);
      })
      .catch(() => {
        if (!cancelled) setPages([]);
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [pdfFile?.filePath]);

  const updateFromPointer = (clientX: number, clientY: number) => {
    const el = boxRef.current;
    if (!el) return;
    const rect = el.getBoundingClientRect();
    if (rect.width <= 10 || rect.height <= 10) return;
    const nx = Math.min(0.92, Math.max(0.08, (clientX - rect.left) / rect.width));
    const ny = Math.min(0.92, Math.max(0.08, (clientY - rect.top) / rect.height));
    onChangeCoords(Number(nx.toFixed(3)), Number(ny.toFixed(3)), 'custom');
  };

  const handlePointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    e.currentTarget.setPointerCapture(e.pointerId);
    setDragging(true);
    updateFromPointer(e.clientX, e.clientY);
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    if (!dragging) return;
    updateFromPointer(e.clientX, e.clientY);
  };

  const handlePointerUp = (e: React.PointerEvent<HTMLDivElement>) => {
    setDragging(false);
    if (e.currentTarget.hasPointerCapture(e.pointerId)) {
      e.currentTarget.releasePointerCapture(e.pointerId);
    }
  };

  const activeThumb = pages[pageIdx] || '';
  const toneClass = BADGE_TONE_CLASS[colorTone] || BADGE_TONE_CLASS.red;

  return (
    <div className="space-y-2 rounded-xl border border-slate-200/90 bg-white p-3 dark:border-slate-800 dark:bg-slate-900">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <span className="inline-flex items-center gap-1.5 text-[12px] font-semibold text-slate-700 dark:text-slate-200">
          <Crosshair className="h-3.5 w-3.5 text-red-600" />
          <span>Chấm / kéo vị trí đặt trực tiếp trên trang PDF</span>
        </span>
        <span className="font-mono text-[11px] text-slate-400">
          X: {Math.round(xPct * 100)}% · Y: {Math.round(yPct * 100)}%
        </span>
      </div>

      <div className="flex flex-wrap gap-1">
        {PRESET_COORDS.map((p) => {
          const isNear = Math.abs(xPct - p.x) < 0.04 && Math.abs(yPct - p.y) < 0.04;
          return (
            <button
              key={p.id}
              type="button"
              onClick={() => onChangeCoords(p.x, p.y, p.id)}
              className={`rounded-md border px-2 py-1 text-[11px] font-medium transition-colors ${
                isNear
                  ? 'border-red-500 bg-red-50 text-red-700 dark:border-red-700 dark:bg-red-950/50 dark:text-red-300'
                  : 'border-slate-200 bg-slate-50 text-slate-600 hover:bg-slate-100 dark:border-slate-800 dark:bg-slate-950 dark:text-slate-300'
              }`}
            >
              {p.label}
            </button>
          );
        })}
      </div>

      {!pdfFile ? (
        <div className="rounded-lg border border-dashed border-slate-200 px-3 py-5 text-center text-xs text-slate-400 dark:border-slate-800">
          Nạp tệp PDF ở trên để hiển thị mặt giấy trực quan và chấm tọa độ đặt dấu.
        </div>
      ) : loading ? (
        <div className="flex h-48 items-center justify-center gap-2 rounded-lg bg-slate-50 text-xs text-slate-500 dark:bg-slate-950">
          <Loader2 className="h-4 w-4 animate-spin text-red-600" />
          <span>Đang dựng ảnh thu nhỏ trang PDF...</span>
        </div>
      ) : activeThumb ? (
        <div className="space-y-1.5">
          <div className="flex justify-center rounded-lg bg-slate-100/80 p-2 dark:bg-slate-950">
            <div
              ref={boxRef}
              onPointerDown={handlePointerDown}
              onPointerMove={handlePointerMove}
              onPointerUp={handlePointerUp}
              className="relative inline-block max-h-[270px] cursor-crosshair select-none overflow-hidden rounded border border-slate-300 bg-white shadow-sm touch-none dark:border-slate-700"
            >
              <img
                src={activeThumb}
                alt={`Trang ${pageIdx + 1}`}
                draggable={false}
                className="max-h-[268px] w-auto object-contain pointer-events-none"
              />
              <div
                style={{
                  left: `${xPct * 100}%`,
                  top: `${yPct * 100}%`,
                  width: `${Math.min(48, Math.max(16, widthPct))}%`,
                  transform: `translate(-50%, -50%) rotate(${angleDeg}deg)`,
                }}
                className={`pointer-events-none absolute flex items-center justify-center rounded border-2 px-1.5 py-1 text-center text-[9.5px] font-bold uppercase leading-tight shadow ${toneClass}`}
              >
                <span className="truncate">{badgeLabel}</span>
              </div>
            </div>
          </div>

          {pages.length > 1 ? (
            <div className="flex items-center justify-center gap-2 text-[11px] text-slate-600 dark:text-slate-300">
              <button
                type="button"
                disabled={pageIdx === 0}
                onClick={() => setPageIdx((i) => Math.max(0, i - 1))}
                className="rounded border border-slate-200 p-0.5 disabled:opacity-40 dark:border-slate-700"
              >
                <ChevronLeft className="h-3.5 w-3.5" />
              </button>
              <span>
                Xem mẫu trên Trang {pageIdx + 1}/{pages.length}
              </span>
              <button
                type="button"
                disabled={pageIdx >= pages.length - 1}
                onClick={() => setPageIdx((i) => Math.min(pages.length - 1, i + 1))}
                className="rounded border border-slate-200 p-0.5 disabled:opacity-40 dark:border-slate-700"
              >
                <ChevronRight className="h-3.5 w-3.5" />
              </button>
            </div>
          ) : null}
        </div>
      ) : null}
    </div>
  );
}
