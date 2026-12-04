import { describe, expect, it } from 'vitest';
import { DOMAIN_GROUPS, TOOL_CATALOG, getToolMeta } from '../config/navigation';
import {
  MAX_UNDO_SNAPSHOTS,
  createInitialShelfState,
  popShelfUndo,
  pushShelfSnapshot,
} from '../context/sessionSnapshot';
import {
  buildDownloadUrl,
  buildPreviewUrl,
  extractBaseFilename,
  getExtension,
} from '../services/api';
import type { SessionFile } from '../types/workspace';

function makeFile(name: string, idx = 1): SessionFile {
  return {
    id: `sf_${idx}`,
    filename: name,
    filePath: `.web_outputs/${name}`,
    ext: getExtension(name),
    sourceLabel: 'UnitTest',
    addedAt: 1700000000000 + idx,
  };
}

describe('SessionFile Undo Snapshot Stack (v6.0)', () => {
  it('pushes snapshots and pops them LIFO cleanly', () => {
    let state = createInitialShelfState([]);
    const f1 = makeFile('hop_dong.docx', 1);
    const f2 = makeFile('bao_cao.xlsx', 2);

    state = pushShelfSnapshot(state, [f1]);
    state = pushShelfSnapshot(state, [f2, f1]);
    expect(state.current).toHaveLength(2);
    expect(state.undoStack).toHaveLength(2);

    state = popShelfUndo(state);
    expect(state.current.map((f) => f.filename)).toEqual(['hop_dong.docx']);

    state = popShelfUndo(state);
    expect(state.current).toEqual([]);
    expect(popShelfUndo(state)).toEqual(state);
  });

  it('caps undo history at MAX_UNDO_SNAPSHOTS', () => {
    let state = createInitialShelfState([]);
    for (let i = 1; i <= MAX_UNDO_SNAPSHOTS + 5; i++) {
      state = pushShelfSnapshot(state, [makeFile(`file_${i}.pdf`, i)]);
    }
    expect(state.undoStack).toHaveLength(MAX_UNDO_SNAPSHOTS);
  });
});

describe('API Path & Extension Helpers', () => {
  it('extracts filenames across POSIX & Windows paths and encodes URLs safely', () => {
    expect(extractBaseFilename('C:\\Users\\HP\\Docs\\Bao Cao #1.docx')).toBe('Bao Cao #1.docx');
    expect(getExtension('Report.Final.XLSX')).toBe('xlsx');
    expect(buildDownloadUrl('Bao Cao #1.docx')).toBe('/api/download/Bao%20Cao%20%231.docx');
    expect(buildPreviewUrl('slide deck.pptx')).toBe('/api/preview/slide%20deck.pptx');
  });
});

describe('LEKHOI Basic Office Edition Navigation', () => {
  it('hides visual presentation and diagram modules while preserving Word, Excel, PDF, and Math', () => {
    const domainIds = DOMAIN_GROUPS.map((g) => g.id);
    expect(domainIds).not.toContain('visual');
    expect(domainIds).toEqual(['home', 'word', 'excel', 'pdf', 'convert']);

    const toolIds = TOOL_CATALOG.map((t) => t.id);
    expect(toolIds).not.toContain('presentation-studio');
    expect(toolIds).not.toContain('diagram-studio');
    expect(toolIds).toContain('word-polish');
    expect(toolIds).toContain('word-math');
    expect(toolIds).toContain('excel-power');
    expect(toolIds).toContain('pdf-pro');
    expect(getToolMeta('presentation-studio').id).toBe('home');
  });
});
