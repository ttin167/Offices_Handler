export function colNumberToLetters(col: number): string {
  let c = col;
  let letters = '';
  while (c > 0) {
    const mod = (c - 1) % 26;
    letters = String.fromCharCode(65 + mod) + letters;
    c = Math.floor((c - mod) / 26);
  }
  return letters || 'A';
}

export function colLettersToNumber(letters: string): number {
  let num = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    num = num * 26 + (upper.charCodeAt(i) - 64);
  }
  return num || 1;
}

export function parseCellAddress(addr?: string): { row: number; col: number } | null {
  if (!addr) return null;
  const match = /^([A-Z]+)(\d+)$/i.exec(addr.trim());
  if (!match) return null;
  return {
    col: colLettersToNumber(match[1]),
    row: Number.parseInt(match[2], 10),
  };
}

export function normalizeHexColor(c?: string | null): string | undefined {
  if (!c) return undefined;
  const s = c.trim();
  if (!s || s === 'auto' || s === 'none' || s === 'transparent') return undefined;
  return s.startsWith('#') ? s : `#${s}`;
}

const MONOSPACE_FONTS = new Set([
  'consolas',
  'courier new',
  'monospace',
  'cascadia code',
  'fira code',
  'jetbrains mono',
]);

export function isMonospaceFont(fontName?: string | null): boolean {
  if (!fontName) return false;
  return MONOSPACE_FONTS.has(fontName.trim().toLowerCase());
}

export function resolveWebFontStack(fontName?: string | null): string {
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
