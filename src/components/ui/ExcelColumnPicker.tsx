import { useMemo, useState } from 'react';
import { Check, Loader2, Search, Table2, X } from 'lucide-react';

function parseCsvList(val: string): string[] {
  return val
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
}

export function ExcelColumnPicker({
  label,
  value,
  onChange,
  columns,
  loading = false,
  mode = 'single',
  placeholder,
  hint,
}: {
  label: string;
  value: string;
  onChange: (next: string) => void;
  columns: string[];
  loading?: boolean;
  mode?: 'single' | 'multi';
  placeholder?: string;
  hint?: string;
}) {
  const [filterText, setFilterText] = useState('');

  const selectedSet = useMemo(() => {
    if (mode === 'single') {
      const v = value.trim();
      return v ? new Set([v]) : new Set<string>();
    }
    return new Set(parseCsvList(value));
  }, [value, mode]);

  const visibleColumns = useMemo(() => {
    if (!filterText.trim()) return columns;
    const q = filterText.trim().toLowerCase();
    return columns.filter((c) => c.toLowerCase().includes(q));
  }, [columns, filterText]);

  const handleToggleColumn = (col: string) => {
    if (mode === 'single') {
      onChange(col);
      return;
    }
    const list = parseCsvList(value);
    if (list.includes(col)) {
      onChange(list.filter((item) => item !== col).join(', '));
    } else {
      onChange([...list, col].join(', '));
    }
  };

  return (
    <div className="space-y-1.5">
      <div className="flex items-center justify-between gap-2">
        <label className="office-label mb-0">{label}</label>
        {loading ? (
          <span className="inline-flex items-center gap-1 text-[11px] text-emerald-600 dark:text-emerald-400">
            <Loader2 className="h-3 w-3 animate-spin" />
            <span>Đang đọc cột...</span>
          </span>
        ) : mode === 'multi' && columns.length > 0 ? (
          <div className="flex items-center gap-1.5 text-[11px]">
            <button
              type="button"
              onClick={() => onChange(columns.join(', '))}
              className="font-medium text-emerald-600 hover:underline dark:text-emerald-400"
            >
              Chọn hết
            </button>
            {value.trim() ? (
              <>
                <span className="text-slate-300 dark:text-slate-700">·</span>
                <button
                  type="button"
                  onClick={() => onChange('')}
                  className="text-slate-400 hover:text-red-600"
                >
                  Xóa
                </button>
              </>
            ) : null}
          </div>
        ) : null}
      </div>

      <div className="relative">
        <input
          type="text"
          value={value}
          onChange={(e) => onChange(e.target.value)}
          placeholder={
            placeholder || (mode === 'multi' ? 'Chọn bên dưới hoặc nhập cách dấu phẩy' : 'Chọn bên dưới hoặc nhập tên cột')
          }
          className="office-input pr-7"
        />
        {value ? (
          <button
            type="button"
            onClick={() => onChange('')}
            className="absolute right-2 top-1/2 -translate-y-1/2 rounded p-0.5 text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
            aria-label="Xóa giá trị cột"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        ) : null}
      </div>

      {columns.length > 0 ? (
        <div className="rounded-lg border border-emerald-200/70 bg-emerald-50/40 p-2 dark:border-emerald-900/50 dark:bg-emerald-950/20">
          {columns.length > 10 ? (
            <div className="mb-1.5 flex items-center gap-1.5 rounded-md border border-slate-200/80 bg-white px-2 py-1 dark:border-slate-800 dark:bg-slate-900">
              <Search className="h-3 w-3 text-slate-400" />
              <input
                type="text"
                value={filterText}
                onChange={(e) => setFilterText(e.target.value)}
                placeholder={`Lọc nhanh trong ${columns.length} cột...`}
                className="w-full bg-transparent text-[11px] text-slate-700 focus:outline-none dark:text-slate-200"
              />
            </div>
          ) : null}

          <div className="flex max-h-24 flex-wrap gap-1 overflow-y-auto">
            {visibleColumns.map((col) => {
              const isSelected = selectedSet.has(col);
              return (
                <button
                  key={col}
                  type="button"
                  onClick={() => handleToggleColumn(col)}
                  className={`inline-flex items-center gap-1 rounded-md border px-2 py-0.5 text-[11px] font-medium transition-all ${
                    isSelected
                      ? 'border-emerald-600 bg-emerald-600 text-white shadow-subtle'
                      : 'border-slate-200/90 bg-white text-slate-700 hover:border-emerald-400 hover:text-emerald-700 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:border-emerald-700'
                  }`}
                >
                  {isSelected ? <Check className="h-2.5 w-2.5" /> : null}
                  <span className="max-w-[150px] truncate">{col}</span>
                </button>
              );
            })}
          </div>
        </div>
      ) : hint ? (
        <p className="text-[11px] text-slate-400">{hint}</p>
      ) : null}
    </div>
  );
}

export function ExcelSheetPicker({
  label,
  value,
  onChange,
  sheets,
  mode = 'single',
  placeholder = 'Mặc định: Sheet đầu tiên',
}: {
  label: string;
  value: string;
  onChange: (next: string) => void;
  sheets: string[];
  mode?: 'single' | 'multi';
  placeholder?: string;
}) {
  const selectedSet = useMemo(() => new Set(parseCsvList(value)), [value]);

  if (mode === 'single' && sheets.length > 0) {
    return (
      <div>
        <label className="office-label">{label}</label>
        <select value={value} onChange={(e) => onChange(e.target.value)} className="office-select">
          <option value="">{placeholder}</option>
          {sheets.map((s) => (
            <option key={s} value={s}>
              {s}
            </option>
          ))}
        </select>
      </div>
    );
  }

  const toggleSheet = (s: string) => {
    const list = parseCsvList(value);
    if (list.includes(s)) {
      onChange(list.filter((item) => item !== s).join(', '));
    } else {
      onChange([...list, s].join(', '));
    }
  };

  return (
    <div className="space-y-1.5">
      <label className="office-label mb-0">{label}</label>
      <input
        type="text"
        value={value}
        onChange={(e) => onChange(e.target.value)}
        placeholder={placeholder}
        className="office-input"
      />
      {sheets.length > 0 ? (
        <div className="flex flex-wrap gap-1 pt-0.5">
          {sheets.map((s) => {
            const active = selectedSet.has(s);
            return (
              <button
                key={s}
                type="button"
                onClick={() => toggleSheet(s)}
                className={`inline-flex items-center gap-1 rounded-md border px-2 py-0.5 text-[11px] font-medium transition-colors ${
                  active
                    ? 'border-emerald-600 bg-emerald-600 text-white'
                    : 'border-slate-200 bg-white text-slate-600 hover:border-emerald-400 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300'
                }`}
              >
                <Table2 className="h-2.5 w-2.5" />
                <span>{s}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}
