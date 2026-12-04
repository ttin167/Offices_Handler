import type { SessionFile } from '../types/workspace';

export const MAX_UNDO_SNAPSHOTS = 10;

export interface SessionShelfState {
  current: SessionFile[];
  undoStack: SessionFile[][];
}

export function createInitialShelfState(initial: SessionFile[] = []): SessionShelfState {
  return {
    current: initial,
    undoStack: [],
  };
}

export function pushShelfSnapshot(
  state: SessionShelfState,
  nextFiles: SessionFile[],
): SessionShelfState {
  const nextUndo = [...state.undoStack, state.current].slice(-MAX_UNDO_SNAPSHOTS);
  return {
    current: nextFiles,
    undoStack: nextUndo,
  };
}

export function popShelfUndo(state: SessionShelfState): SessionShelfState {
  if (state.undoStack.length === 0) return state;
  const previous = state.undoStack[state.undoStack.length - 1];
  return {
    current: previous,
    undoStack: state.undoStack.slice(0, -1),
  };
}
