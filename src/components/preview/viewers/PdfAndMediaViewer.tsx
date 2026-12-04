import React from 'react';
import { Presentation } from 'lucide-react';
import { buildPreviewUrl } from '../../../services/api';

function renderInlineMarkdown(text: string): React.ReactNode[] {
  const parts = text.split(/(`[^`]+`|\*\*[^*]+\*\*)/g);
  return parts.map((part, idx) => {
    if (part.startsWith('`') && part.endsWith('`') && part.length >= 2) {
      return (
        <code
          key={idx}
          className="rounded bg-slate-100 px-1 py-0.5 font-mono text-[11px] text-indigo-700 dark:bg-slate-800 dark:text-indigo-300"
        >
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

export function MarkdownRichViewer({ content }: { content: string }) {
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
        <pre
          key={`code-${i}`}
          className="my-2 overflow-x-auto rounded-lg bg-slate-900 p-3 font-mono text-[11px] text-slate-100"
        >
          {codeLines.join('\n')}
        </pre>,
      );
      i++;
      continue;
    }

    if (line.trim().startsWith('|') && i + 1 < lines.length && /^\s*\|?[\s:|-]+\|/.test(lines[i + 1])) {
      const headers = line
        .split('|')
        .map((s) => s.trim())
        .filter(Boolean);
      i += 2;
      const bodyRows: string[][] = [];
      while (i < lines.length && lines[i].trim().startsWith('|')) {
        bodyRows.push(
          lines[i]
            .split('|')
            .map((s) => s.trim())
            .filter(Boolean),
        );
        i++;
      }
      blocks.push(
        <div key={`tbl-${i}`} className="my-2 overflow-x-auto">
          <table className="w-full border-collapse border border-slate-300 text-xs dark:border-slate-700">
            <thead className="bg-slate-100 dark:bg-slate-800">
              <tr>
                {headers.map((h, hi) => (
                  <th
                    key={hi}
                    className="border border-slate-300 px-2 py-1 text-left font-semibold dark:border-slate-700"
                  >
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
        </div>,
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
      blocks.push(
        <div key={`h-${i}`} className={cls}>
          {renderInlineMarkdown(headingMatch[2])}
        </div>,
      );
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
        </ul>,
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
      </p>,
    );
    i++;
  }

  return (
    <div className="mx-auto max-w-3xl bg-white p-6 text-slate-800 dark:bg-slate-900 dark:text-slate-100">
      {blocks}
    </div>
  );
}

export function PptxSlideGridViewer({
  slides,
}: {
  slides: Array<{ slide_number?: number; url?: string; filename?: string }>;
}) {
  return (
    <div className="space-y-3 p-4">
      <div className="flex items-center gap-1.5 text-xs font-medium text-slate-600 dark:text-slate-300">
        <Presentation className="h-3.5 w-3.5 text-orange-500" />
        <span>Xem trước {slides.length} slides</span>
      </div>
      <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
        {slides.map((sl, sIdx) => {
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
              <img
                src={imgSrc}
                alt={`Slide ${sl.slide_number ?? sIdx + 1}`}
                className="w-full object-contain"
              />
            </div>
          );
        })}
      </div>
    </div>
  );
}
