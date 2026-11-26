import { useCallback, useEffect, useState } from 'react';
import { apiPost } from '../services/api';

export interface ExcelSchemaPayload {
  sheets: string[];
  activeSheet: string;
  columnsBySheet: Record<string, string[]>;
  rowCounts: Record<string, number>;
}

export interface UseExcelSchemaResult extends ExcelSchemaPayload {
  loading: boolean;
  getColumns: (sheetName?: string) => string[];
}

const SCHEMA_CACHE = new Map<string, ExcelSchemaPayload>();

const EMPTY_SCHEMA: ExcelSchemaPayload = {
  sheets: [],
  activeSheet: '',
  columnsBySheet: {},
  rowCounts: {},
};

interface InspectSchemaApiResponse {
  success?: boolean;
  sheets?: string[];
  active_sheet?: string;
  columns_by_sheet?: Record<string, string[]>;
  row_counts?: Record<string, number>;
}

export function useExcelSchema(filePath?: string | null): UseExcelSchemaResult {
  const [schema, setSchema] = useState<ExcelSchemaPayload>(() =>
    filePath && SCHEMA_CACHE.has(filePath) ? SCHEMA_CACHE.get(filePath)! : EMPTY_SCHEMA,
  );
  const [loading, setLoading] = useState(false);

  useEffect(() => {
    if (!filePath) {
      setSchema(EMPTY_SCHEMA);
      setLoading(false);
      return;
    }

    const cached = SCHEMA_CACHE.get(filePath);
    if (cached) {
      setSchema(cached);
      setLoading(false);
      return;
    }

    let cancelled = false;
    setLoading(true);
    apiPost<InspectSchemaApiResponse>('/api/xlsx/inspect-schema', { file_path: filePath })
      .then((res) => {
        if (cancelled) return;
        const next: ExcelSchemaPayload = {
          sheets: Array.isArray(res.sheets) ? res.sheets : [],
          activeSheet: res.active_sheet || res.sheets?.[0] || '',
          columnsBySheet: res.columns_by_sheet || {},
          rowCounts: res.row_counts || {},
        };
        SCHEMA_CACHE.set(filePath, next);
        setSchema(next);
      })
      .catch(() => {
        if (!cancelled) setSchema(EMPTY_SCHEMA);
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [filePath]);

  const getColumns = useCallback(
    (sheetName?: string): string[] => {
      if (!schema.sheets.length) return [];
      const trimmed = (sheetName || '').trim();
      if (trimmed && schema.columnsBySheet[trimmed]) {
        return schema.columnsBySheet[trimmed];
      }
      const first = schema.activeSheet || schema.sheets[0];
      return schema.columnsBySheet[first] || [];
    },
    [schema],
  );

  return {
    ...schema,
    loading,
    getColumns,
  };
}
