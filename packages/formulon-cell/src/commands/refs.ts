import { colFromLetters, formatA1Cell, MAX_COL, MAX_ROW, parseA1Atom } from '../engine/address.js';
import type { EditorRefHighlight } from '../store/types.js';
import { rewriteRefs } from './formula-ref-lexer.js';
import { type R1C1Axis, type R1C1Endpoint, scanR1C1References } from './r1c1-reference.js';

/**
 * F4 reference rotation: cycles between A1, $A$1, A$1, $A1, then back to A1.
 * Operates on the cell reference at `caret` in `text`. Returns the new text
 * + new caret position. If no reference is found, returns the input unchanged.
 */
/** A1-style cell ref or A1:B5 range surfaced in a formula text. */
export interface FormulaRef {
  /** 0-indexed inclusive bounds. */
  r0: number;
  c0: number;
  r1: number;
  c1: number;
  /** Character offsets in the source text (start inclusive, end exclusive). */
  start: number;
  end: number;
  /** Color index 0..N for distinct highlighting. */
  colorIndex: number;
}

export interface FormulaReferenceFormatOptions {
  r1c1?: boolean;
  base?: { row: number; col: number };
}

type FormulaRefCandidate = Omit<FormulaRef, 'colorIndex'>;

function validR1C1Base(
  base: { row: number; col: number } | undefined,
): base is { row: number; col: number } {
  return (
    base !== undefined &&
    Number.isInteger(base.row) &&
    Number.isInteger(base.col) &&
    base.row >= 0 &&
    base.row <= MAX_ROW &&
    base.col >= 0 &&
    base.col <= MAX_COL
  );
}

function resolveR1C1Axis(axis: R1C1Axis, base: number | undefined): number | null {
  if (axis.absolute) return axis.value - 1;
  return base === undefined ? null : base + axis.value;
}

function resolveR1C1Endpoint(
  endpoint: R1C1Endpoint,
  base: { row: number; col: number } | undefined,
): { row: number; col: number } | null {
  if ((!endpoint.row.absolute || !endpoint.column.absolute) && !validR1C1Base(base)) return null;
  const row = resolveR1C1Axis(endpoint.row, base?.row);
  const col = resolveR1C1Axis(endpoint.column, base?.col);
  if (row === null || col === null || row < 0 || col < 0 || row > MAX_ROW || col > MAX_COL)
    return null;
  return { row, col };
}

function mergeColonConnectedCandidates(
  text: string,
  candidates: FormulaRefCandidate[],
): FormulaRefCandidate[] {
  const merged: FormulaRefCandidate[] = [];
  for (const candidate of candidates) {
    const previous = merged[merged.length - 1];
    if (previous && /^\s*:\s*$/u.test(text.slice(previous.end, candidate.start))) {
      previous.r0 = Math.min(previous.r0, candidate.r0);
      previous.c0 = Math.min(previous.c0, candidate.c0);
      previous.r1 = Math.max(previous.r1, candidate.r1);
      previous.c1 = Math.max(previous.c1, candidate.c1);
      previous.end = candidate.end;
    } else {
      merged.push({ ...candidate });
    }
  }
  return merged;
}

function assignReferenceColors(candidates: FormulaRefCandidate[]): FormulaRef[] {
  const colorMap = new Map<string, number>();
  return candidates.map((ref) => {
    const key = `${ref.r0}:${ref.c0}:${ref.r1}:${ref.c1}`;
    let colorIndex = colorMap.get(key);
    if (colorIndex === undefined) {
      colorIndex = colorMap.size;
      colorMap.set(key, colorIndex);
    }
    return { ...ref, colorIndex };
  });
}

function a1ReferenceCandidates(text: string): FormulaRefCandidate[] {
  const candidates: FormulaRefCandidate[] = [];
  rewriteRefs(text, (token, start) => {
    if (token.kind !== 'cell') return null;
    const headStart = start + token.sheetQual.length;
    const headEnd =
      headStart +
      token.a.label.length +
      token.a.rowStr.length +
      (token.a.absCol ? 1 : 0) +
      (token.a.absRow ? 1 : 0);
    const headM = text.slice(headStart, headEnd);
    const head = parseA1Atom(headM);
    const tailM = token.b
      ? text.slice(start + token.sheetQual.length + headM.length + 1, token.end)
      : undefined;
    const tail = tailM ? parseA1Atom(tailM) : head;
    if (!head || !tail) return null;
    candidates.push({
      r0: Math.min(head.row, tail.row),
      c0: Math.min(head.col, tail.col),
      r1: Math.max(head.row, tail.row),
      c1: Math.max(head.col, tail.col),
      start,
      end: token.end,
    });
    return null;
  });
  return mergeColonConnectedCandidates(text, candidates);
}

function r1c1ReferenceCandidates(
  text: string,
  base: { row: number; col: number } | undefined,
): FormulaRefCandidate[] {
  const candidates: FormulaRefCandidate[] = [];
  for (const reference of scanR1C1References(text)) {
    const endpoints: { row: number; col: number }[] = [];
    let isValid = true;
    for (const endpoint of reference.endpoints) {
      const coordinate = resolveR1C1Endpoint(endpoint, base);
      if (!coordinate) {
        isValid = false;
        break;
      }
      endpoints.push(coordinate);
    }
    if (!isValid || endpoints.length === 0) continue;
    const rows = endpoints.map(({ row }) => row);
    const cols = endpoints.map(({ col }) => col);
    candidates.push({
      r0: Math.min(...rows),
      c0: Math.min(...cols),
      r1: Math.max(...rows),
      c1: Math.max(...cols),
      start: reference.start,
      end: reference.end,
    });
  }
  return candidates;
}

/** Extract every cell or range reference from a formula text. The returned
 *  list is in source order with a stable per-target color index so callers
 *  can paint distinct highlights for each ref, the same way spreadsheets do
 *  while editing a formula. */
export function extractRefs(
  text: string,
  options: FormulaReferenceFormatOptions = {},
): FormulaRef[] {
  if (!text.startsWith('=')) return [];
  const candidates = options.r1c1
    ? r1c1ReferenceCandidates(text, options.base)
    : a1ReferenceCandidates(text);
  return assignReferenceColors(candidates);
}

/** Grid highlights for the references in a formula draft, with relative R1C1
 *  refs resolved against `base`, the cell the draft belongs to. */
export function editorRefHighlights(
  text: string,
  base: { row: number; col: number },
  r1c1: boolean,
): EditorRefHighlight[] {
  return extractRefs(text, { r1c1, base: { row: base.row, col: base.col } }).map(
    ({ r0, c0, r1, c1, colorIndex }) => ({ r0, c0, r1, c1, colorIndex }),
  );
}

/** Distinct accent colors used for formula-edit reference highlighting. They
 *  loop after this list is exhausted (spreadsheets use ~8). */
export const REF_HIGHLIGHT_COLORS: readonly string[] = [
  '#1f7ae0',
  '#d96f2c',
  '#3aa757',
  '#a83cb2',
  '#cf3a4c',
  '#1f998c',
  '#946a00',
  '#3953c4',
];

/** The Mac desktop's reference colours, in order of first appearance (Excel
 *  Mac, sRGB): blue, red, purple, green. Later references cycle. */
export const MAC_REF_HIGHLIGHT_COLORS: readonly string[] = [
  '#306ac8',
  '#c2343d',
  '#8256b8',
  '#007d1f',
];

export interface F4Result {
  text: string;
  caret: number;
}

export function rotateRefAt(
  text: string,
  caret: number,
  options: FormulaReferenceFormatOptions = {},
): F4Result {
  if (options.r1c1) return rotateR1C1ReferenceAt(text, caret, options.base);
  let rotated: F4Result | null = null;
  rewriteRefs(text, (token, tokenStart) => {
    if (rotated || token.kind !== 'cell') return null;
    const firstStart = tokenStart + token.sheetQual.length;
    const firstEnd =
      firstStart +
      token.a.label.length +
      token.a.rowStr.length +
      (token.a.absCol ? 1 : 0) +
      (token.a.absRow ? 1 : 0);
    const secondStart = firstEnd + 1;
    const secondEnd = token.end;
    const endpoint =
      caret >= secondStart && caret <= secondEnd && token.b
        ? { start: secondStart, end: secondEnd }
        : caret >= firstStart && caret <= firstEnd
          ? { start: firstStart, end: firstEnd }
          : null;
    if (!endpoint) return null;
    const raw = text.slice(endpoint.start, endpoint.end);
    const match = /^(\$?)([A-Za-z]+)(\$?)(\d+)$/.exec(raw);
    if (!match) return null;
    const [, dCol, letters, dRow, digits] = match;
    const next = nextStep(dCol === '$', dRow === '$');
    const replacement = `${next.col ? '$' : ''}${letters}${next.row ? '$' : ''}${digits}`;
    rotated = {
      text: `${text.slice(0, endpoint.start)}${replacement}${text.slice(endpoint.end)}`,
      caret: endpoint.start + replacement.length,
    };
    return null;
  });
  return rotated ?? { text, caret };
}

function formatR1C1Axis(
  prefix: 'R' | 'C',
  absolute: boolean,
  coordinate: number,
  base: number,
): string {
  if (absolute) return `${prefix}${coordinate + 1}`;
  const delta = coordinate - base;
  return delta === 0 ? prefix : `${prefix}[${delta}]`;
}

function rotateR1C1ReferenceAt(
  text: string,
  caret: number,
  base: { row: number; col: number } | undefined,
): F4Result {
  if (!validR1C1Base(base)) return { text, caret };
  for (const reference of scanR1C1References(text)) {
    const endpoint = reference.endpoints.find(
      (candidate) => caret >= candidate.start && caret <= candidate.end,
    );
    if (!endpoint) continue;
    const coordinate = resolveR1C1Endpoint(endpoint, base);
    if (!coordinate) return { text, caret };
    const next = nextStep(endpoint.column.absolute, endpoint.row.absolute);
    const replacement =
      `${formatR1C1Axis('R', next.row, coordinate.row, base.row)}` +
      `${formatR1C1Axis('C', next.col, coordinate.col, base.col)}`;
    return {
      text: `${text.slice(0, endpoint.start)}${replacement}${text.slice(endpoint.end)}`,
      caret: endpoint.start + replacement.length,
    };
  }
  return { text, caret };
}

function nextStep(absCol: boolean, absRow: boolean): { col: boolean; row: boolean } {
  // Spreadsheet order: A1 -> $A$1 -> A$1 -> $A1 -> A1
  if (!absCol && !absRow) return { col: true, row: true };
  if (absCol && absRow) return { col: false, row: true };
  if (!absCol && absRow) return { col: true, row: false };
  return { col: false, row: false };
}

/** Resolve one R1C1 atom against `base` into A1 text (`$B$5`), or `#REF!`. */
export const r1c1AtomToA1 = (raw: string, base: { row: number; col: number }): string => {
  const reference = scanR1C1References(raw).find(
    (candidate) => candidate.start === 0 && candidate.end === raw.length && !candidate.qualifier,
  );
  const endpoint = reference?.endpoints[0];
  if (reference?.endpoints.length !== 1 || !endpoint) return raw;
  const coordinate = resolveR1C1Endpoint(endpoint, base);
  if (!coordinate) return '#REF!';
  return formatResolvedA1Endpoint(endpoint, coordinate);
};

function formatResolvedA1Endpoint(
  endpoint: R1C1Endpoint,
  coordinate: { row: number; col: number },
): string {
  const a1 = formatA1Cell(coordinate.row, coordinate.col);
  const parts = /^([A-Z]+)(\d+)$/.exec(a1);
  if (!parts) return a1;
  return `${endpoint.column.absolute ? '$' : ''}${parts[1]}${endpoint.row.absolute ? '$' : ''}${parts[2]}`;
}

/** Convert R1C1 references in a user-authored formula into A1 references for
 *  the workbook engine. This keeps the public R1C1 editing surface while
 *  preserving the existing A1 formula backend. */
export function normalizeR1C1Formula(formula: string, base: { row: number; col: number }): string {
  if (!formula.startsWith('=')) return formula;
  let output = '';
  let cursor = 0;
  for (const reference of scanR1C1References(formula, { includeExternal: true })) {
    const converted = reference.endpoints.map((endpoint) => {
      const coordinate = resolveR1C1Endpoint(endpoint, base);
      return coordinate ? formatResolvedA1Endpoint(endpoint, coordinate) : '#REF!';
    });
    output += formula.slice(cursor, reference.start);
    let endpointCursor = reference.start;
    for (let index = 0; index < reference.endpoints.length; index += 1) {
      const endpoint = reference.endpoints[index];
      const formatted = converted[index];
      if (!endpoint || formatted === undefined) continue;
      output += formula.slice(endpointCursor, endpoint.start);
      output += formatted;
      endpointCursor = endpoint.end;
    }
    output += formula.slice(endpointCursor, reference.end);
    cursor = reference.end;
  }
  return `${output}${formula.slice(cursor)}`;
}

const a1AtomToR1C1 = (raw: string, base: { row: number; col: number }): string => {
  if (!validR1C1Base(base)) return raw;
  const m = /^(\$?)([A-Za-z]+)(\$?)(\d+)$/.exec(raw);
  if (!m) return raw;
  const colAbs = m[1] === '$';
  const rowAbs = m[3] === '$';
  const col = colFromLetters(m[2] ?? '');
  const row = Number.parseInt(m[4] ?? '', 10) - 1;
  if (row < 0 || col < 0 || row > MAX_ROW || col > MAX_COL) return raw;
  const r = rowAbs ? `R${row + 1}` : row === base.row ? 'R' : `R[${row - base.row}]`;
  const c = colAbs ? `C${col + 1}` : col === base.col ? 'C' : `C[${col - base.col}]`;
  return `${r}${c}`;
};

/** Format stored A1 formulas as R1C1 for formula-bar / inline-editor display.
 *  The workbook still stores A1 formulas; this is a presentation transform. */
export function formatA1FormulaAsR1C1(formula: string, base: { row: number; col: number }): string {
  if (!formula.startsWith('=')) return formula;
  return rewriteRefs(formula, (token, start) => {
    if (token.kind !== 'cell') return formula.slice(start, token.end);
    const headStart = start + token.sheetQual.length;
    const headEnd =
      headStart +
      token.a.label.length +
      token.a.rowStr.length +
      (token.a.absCol ? 1 : 0) +
      (token.a.absRow ? 1 : 0);
    const head = a1AtomToR1C1(formula.slice(headStart, headEnd), base);
    if (!token.b) return `${formula.slice(start, headStart)}${head}`;
    const tailStart = headEnd + 1;
    const tail = a1AtomToR1C1(formula.slice(tailStart, token.end), base);
    return `${formula.slice(start, headStart)}${head}${formula.slice(headEnd, tailStart)}${tail}`;
  });
}

export type {
  ActiveSignature,
  FormulaScanOptions,
  FormulaSelectionRange,
  FunctionCallSpan,
} from './formula-function-calls.js';
export {
  dblClickRange,
  findActiveSignature,
  findFunctionCallAtCaret,
  suggestFunctions,
} from './formula-function-calls.js';
// Keep this export path stable while sharing the catalog with the formula lexer.
export { FUNCTION_NAMES } from './formula-function-names.js';
export { FUNCTION_SIGNATURES } from './formula-function-signatures.js';
// `shiftFormulaRefs` (relative-offset shifting for fill/paste/ctrl-enter) now
// lives in the shared reference-rewriting module alongside the structural-edit
// transforms, so all three share one tokenizer (function-name, sheet-qualifier,
// range, and grid-bound handling). Re-exported here for existing import sites.
export { shiftFormulaRefs } from './formula-refs.js';

/** A single `@` implicit-intersection operator surfaced in a formula text.
 *  Desktop spreadsheets prefix existing pre-dynamic-array formulas with `@` to opt
 *  individual references out of array spilling. The UI surfaces these as a
 *  hint while editing so the operator's effect is visible. */
export interface ImplicitIntersection {
  /** Character offset of the `@` itself. */
  at: number;
  /** Source-order index, used for stable tooltip placement. */
  index: number;
}

/** Find every top-level `@` implicit-intersection operator in `formula`. The
 *  scanner skips `@` characters inside string literals and inside structured
 *  refs (`Table[@col]` — there `@` is a ref operator, not the intersection
 *  operator). Returns positions in source order. */
export function findImplicitIntersections(formula: string): ImplicitIntersection[] {
  if (!formula.startsWith('=')) return [];
  const out: ImplicitIntersection[] = [];
  let inString = false;
  let bracketDepth = 0;
  for (let i = 0; i < formula.length; i += 1) {
    const ch = formula[i];
    if (ch === '"') {
      inString = !inString;
      continue;
    }
    if (inString) continue;
    if (ch === '[') {
      bracketDepth += 1;
      continue;
    }
    if (ch === ']') {
      if (bracketDepth > 0) bracketDepth -= 1;
      continue;
    }
    if (ch === '@' && bracketDepth === 0) {
      // the spreadsheet's implicit-intersection `@` only attaches to ref-like targets:
      // a name, a sheet-qualified ref, or an open paren (function call).
      const next = formula[i + 1] ?? '';
      if (!/[A-Za-z_(']/.test(next)) continue;
      out.push({ at: i, index: out.length });
    }
  }
  return out;
}

/** True when `caret` sits immediately after a recognised implicit-intersection
 *  `@` operator (one character or more — handy for showing a hint while the
 *  user is mid-typing the operand). */
export function caretInsideImplicitIntersection(formula: string, caret: number): boolean {
  const ops = findImplicitIntersections(formula);
  for (const op of ops) {
    if (caret > op.at && caret <= op.at + 16) return true;
  }
  return false;
}
