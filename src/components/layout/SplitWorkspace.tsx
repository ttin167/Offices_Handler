import React, { useCallback, useEffect, useRef, useState, type CSSProperties } from 'react';
import { GripVertical } from 'lucide-react';
import { Badge } from '../ui/Badge';
import type { DomainAccent } from '../../types/workspace';
import { ACCENT_CLASSES } from '../../config/navigation';
import { InlinePreviewPane, type PreviewTarget } from '../preview/InlinePreviewPane';

const ACCENT_TO_BADGE_TONE: Record<
  DomainAccent,
  'slate' | 'blue' | 'green' | 'red' | 'orange' | 'indigo'
> = {
  neutral: 'slate',
  word: 'blue',
  excel: 'green',
  pdf: 'red',
  slide: 'orange',
  studio: 'indigo',
};

const STORAGE_KEY = 'agy.office.splitPct';

function readInitialPct(fallback: number): number {
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) return fallback;
    const parsed = Number.parseFloat(raw);
    if (Number.isFinite(parsed) && parsed >= 30 && parsed <= 62) {
      return parsed;
    }
  } catch {
    // ignore storage errors
  }
  return fallback;
}

export function SplitWorkspace({
  title,
  subtitle,
  badgeText,
  accent = 'studio',
  topToolbar,
  leftPanel,
  stickyFooter,
  resultPanel,
  previewTarget,
  compareSourceTarget,
  rightHeaderExtra,
  defaultSplitPct = 42,
}: {
  title: string;
  subtitle: string;
  badgeText?: string;
  accent?: DomainAccent;
  topToolbar?: React.ReactNode;
  leftPanel: React.ReactNode;
  stickyFooter?: React.ReactNode;
  resultPanel?: React.ReactNode;
  previewTarget?: PreviewTarget | null;
  compareSourceTarget?: PreviewTarget | null;
  rightHeaderExtra?: React.ReactNode;
  defaultSplitPct?: number;
}) {
  const containerRef = useRef<HTMLDivElement | null>(null);
  const [leftPct, setLeftPct] = useState<number>(() =>
    typeof window !== 'undefined' ? readInitialPct(defaultSplitPct) : defaultSplitPct,
  );
  const [dragging, setDragging] = useState(false);

  const persistPct = useCallback((pct: number) => {
    try {
      window.localStorage.setItem(STORAGE_KEY, pct.toFixed(1));
    } catch {
      // ignore
    }
  }, []);

  useEffect(() => {
    if (!dragging) return;

    const onMove = (e: MouseEvent) => {
      const el = containerRef.current;
      if (!el) return;
      const rect = el.getBoundingClientRect();
      if (rect.width <= 400) return;
      const next = ((e.clientX - rect.left) / rect.width) * 100;
      const clamped = Math.min(62, Math.max(30, next));
      setLeftPct(clamped);
    };

    const onUp = () => {
      setDragging(false);
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  }, [dragging]);

  useEffect(() => {
    if (!dragging) {
      persistPct(leftPct);
    }
  }, [dragging, leftPct, persistPct]);

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-start justify-between gap-3 border-b border-slate-200/85 pb-3.5 dark:border-slate-800/90">
        <div>
          <div className="flex flex-wrap items-center gap-2">
            <h1 className="text-[18px] font-semibold tracking-tight text-slate-900 dark:text-slate-50">
              {title}
            </h1>
            {badgeText ? <Badge tone={ACCENT_TO_BADGE_TONE[accent]}>{badgeText}</Badge> : null}
          </div>
          <p className="mt-0.5 text-[12.5px] text-slate-500 dark:text-slate-400">{subtitle}</p>
        </div>
        {rightHeaderExtra ? <div className="flex items-center gap-2">{rightHeaderExtra}</div> : null}
      </div>

      {topToolbar ? <div>{topToolbar}</div> : null}

      <div
        ref={containerRef}
        style={{ '--split-left': `${leftPct}%` } as CSSProperties}
        className={`flex flex-col gap-4 lg:flex-row lg:items-start lg:gap-0 ${
          dragging ? 'select-none cursor-col-resize' : ''
        }`}
      >
        {/* Left Configuration Column */}
        <div className="w-full shrink-0 lg:w-[var(--split-left)]">
          <div
            className={`flex flex-col overflow-hidden rounded-2xl border border-slate-200/90 border-t-[3px] bg-white shadow-panel dark:border-slate-800 dark:bg-slate-900 ${ACCENT_CLASSES[accent].border}`}
          >
            <div className="space-y-4 p-4 sm:p-5">{leftPanel}</div>
            {stickyFooter ? (
              <div className="sticky bottom-0 z-10 border-t border-slate-200/80 bg-white/95 px-4 py-3 backdrop-blur sm:px-5 dark:border-slate-800 dark:bg-slate-900/95">
                {stickyFooter}
              </div>
            ) : null}
          </div>
        </div>

        {/* Interactive Drag Handle (Desktop) */}
        <div
          role="separator"
          aria-orientation="vertical"
          title="Kéo để thay đổi tỷ lệ hai khung (Nhấp đúp để đặt lại mặc định)"
          onMouseDown={() => setDragging(true)}
          onDoubleClick={() => {
            setLeftPct(defaultSplitPct);
            persistPct(defaultSplitPct);
          }}
          className="group hidden w-4 shrink-0 cursor-col-resize items-center justify-center self-stretch lg:flex"
        >
          <div
            className={`flex h-12 w-1.5 items-center justify-center rounded-full transition-all ${
              dragging
                ? 'h-24 bg-indigo-500'
                : 'bg-slate-200 group-hover:h-20 group-hover:bg-indigo-400 dark:bg-slate-800 dark:group-hover:bg-indigo-500'
            }`}
          >
            <GripVertical className="h-3 w-3 text-slate-400 opacity-0 group-hover:opacity-100" />
          </div>
        </div>

        {/* Right Preview & Result Column */}
        <div className="min-w-0 flex-1 space-y-4">
          {resultPanel}
          {previewTarget !== undefined ? (
            <InlinePreviewPane target={previewTarget} compareSourceTarget={compareSourceTarget} />
          ) : null}
        </div>
      </div>
    </div>
  );
}
