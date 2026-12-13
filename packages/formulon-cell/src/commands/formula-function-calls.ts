/** Finds the function call around the caret: name suggestions, the active signature and double-click argument selection. */
import { formulaCaretContext, formulaIdentifierPrefix } from './formula-edit-context.js';
import { FUNCTION_NAMES } from './formula-function-names.js';
import { FUNCTION_SIGNATURES } from './formula-function-signatures.js';

/** Formula-text options shared by the argument scanner and editor helpers. */
export interface FormulaScanOptions {
  /** Active workbook list separator. Excel uses `;` for the German/French
   * profiles and `,` for the canonical and other supported profiles. */
  listSeparator?: string;
  /** Resolve a user-facing function alias to its canonical catalog name. */
  resolveKnownName?: (rawName: string) => string | null;
}

const formulaListSeparator = (value: string | undefined): ',' | ';' => (value === ';' ? ';' : ',');

const isUnicodeIdentifierChar = (value: string | undefined): boolean =>
  value !== undefined && /[\p{L}\p{N}_.]/u.test(value);

/** Find the partial function-name token immediately before `caret` and
 *  return matching candidates. Returns `null` when the caret is not in a
 *  position that warrants a function suggestion (e.g. inside a string).
 *
 *  When `opts.names` is supplied (e.g. from `wb.functionNames()`), it
 *  is preferred over `FUNCTION_NAMES` so engine-registered functions
 *  beyond our hand-curated 98-entry list show up in autocomplete. */
export function suggestFunctions(
  text: string,
  caret: number,
  max = 8,
  opts: { names?: readonly string[] } = {},
): { token: string; tokenStart: number; matches: string[] } | null {
  // Only suggest in formula expressions and at a function name immediately
  // before its opening parenthesis.
  const caretContext = formulaCaretContext(text, caret);
  if (!text.startsWith('=') || (caretContext !== 'expression' && caretContext !== 'function'))
    return null;
  // Same token boundary as custom functions and defined names, so a candidate
  // cannot match only the suffix after a dot or backslash. Dotted names such as
  // BETA.DIST are one token; decimal literals still fail the leading-letter check below.
  const { token, tokenStart } = formulaIdentifierPrefix(text, caret);
  if (token.length < 1) return null;
  if (!/^[\p{L}_]/u.test(token)) return null;
  const upper = token.toLocaleUpperCase();
  const source = opts.names ?? FUNCTION_NAMES;
  // Names that start with the token come first, then those containing it, as on the desktop.
  const prefix = source.filter((n) => n.toLocaleUpperCase().startsWith(upper));
  const inner = source.filter((n) => {
    const name = n.toLocaleUpperCase();
    return !name.startsWith(upper) && name.includes(upper);
  });
  const matches = [...prefix, ...inner].slice(0, max);
  if (matches.length === 0) return null;
  return { token, tokenStart, matches };
}

/** Resolved signature for the function call enclosing `caret`, or null when
 *  the caret isn't inside a known function. `activeArgIndex` is 0-based and
 *  bumps once per top-level comma between the opening `(` and the caret. */
export interface ActiveSignature {
  name: string;
  args: readonly string[];
  activeArgIndex: number;
}

export function findActiveSignature(
  text: string,
  caret: number,
  options: FormulaScanOptions & {
    /** Argument labels for a host-registered function without a built-in signature. */
    getCustomFunctionArgs?: (name: string) => readonly string[] | undefined;
    /** Whether a function with no argument labels is still known; it is reported with no args. */
    isKnownFunction?: (name: string) => boolean;
  } = {},
): ActiveSignature | null {
  // Resolve every syntactic name first so an unknown innermost call masks an
  // enclosing known call, matching the historical helper. The static
  // signature lookup below decides whether that selected call is supported.
  const span = findFunctionCallAtCaret(
    text,
    caret,
    options.resolveKnownName ?? ((rawName) => rawName.toUpperCase()),
    options.listSeparator,
  );
  if (!span) return null;
  // The legacy helper intentionally reports no signature once the caret has
  // moved past a complete top-level call. The span API keeps that boundary
  // eligible for editors that need to select the just-closed call.
  if (span.complete && span.closeParen !== null && caret === span.closeParen + 1) {
    return null;
  }
  const args =
    FUNCTION_SIGNATURES[span.canonicalName] ??
    options.getCustomFunctionArgs?.(span.canonicalName) ??
    (options.isKnownFunction?.(span.canonicalName) ? [] : undefined);
  if (!args) return null;
  return {
    name: span.canonicalName,
    args,
    activeArgIndex: span.activeArgumentIndex,
  };
}

const isNameChar = (c: string | undefined): boolean => isUnicodeIdentifierChar(c);

/** When `pos` sits on (or directly after) an identifier that is followed by
 *  `(` — i.e. a function name — return that identifier's `[start, end)`
 *  range. Returns null otherwise. */
function functionNameRangeAt(formula: string, pos: number): FormulaSelectionRange | null {
  let start = pos;
  let end = pos;
  while (start > 0 && isNameChar(formula[start - 1])) start -= 1;
  while (end < formula.length && isNameChar(formula[end])) end += 1;
  if (end <= start) return null;
  // A function name starts with a letter or underscore (not a digit/dot).
  if (!/[\p{L}_]/u.test(formula[start] ?? '')) return null;
  let k = end;
  while (k < formula.length && formula[k] === ' ') k += 1;
  if (formula[k] !== '(') return null;
  return { start, end };
}

const trimmedRange = (
  formula: string,
  rawStart: number,
  rawEnd: number,
): FormulaSelectionRange | null => {
  let start = rawStart;
  let end = rawEnd;
  while (start < end && formula[start] === ' ') start += 1;
  while (end > start && formula[end - 1] === ' ') end -= 1;
  return start < end ? { start, end } : null;
};

/** A `[start, end)` slice of a formula string. */
export interface FormulaSelectionRange {
  start: number;
  end: number;
}

/** The source spans belonging to the function call enclosing a formula caret. */
export interface FunctionCallSpan {
  rawName: string;
  canonicalName: string;
  name: FormulaSelectionRange;
  call: FormulaSelectionRange;
  openParen: number;
  closeParen: number | null;
  argumentSpans: readonly FormulaSelectionRange[];
  activeArgumentIndex: number;
  complete: boolean;
  /** Whether an EOF-incomplete call can be safely closed by an editor. */
  safeToComplete: boolean;
}

type FormulaDelimiterKind = 'paren' | 'brace' | 'bracket';

interface FormulaDelimiter {
  kind: FormulaDelimiterKind;
  call: FunctionCallRecord | null;
}

interface FunctionCallRecord {
  rawName: string;
  name: FormulaSelectionRange;
  openParen: number;
  closeParen: number | null;
  separators: number[];
}

const isFormulaIdentifierChar = (value: string | undefined): boolean =>
  isUnicodeIdentifierChar(value);

const functionNameBeforeParen = (
  formula: string,
  openParen: number,
): FormulaSelectionRange | null => {
  let nameEnd = openParen;
  while (nameEnd > 0 && /\s/.test(formula[nameEnd - 1] ?? '')) nameEnd -= 1;
  let nameStart = nameEnd;
  while (nameStart > 0 && isFormulaIdentifierChar(formula[nameStart - 1])) nameStart -= 1;
  if (nameStart === nameEnd || !/[\p{L}_]/u.test(formula[nameStart] ?? '')) return null;
  return { start: nameStart, end: nameEnd };
};

const delimiterKindFor = (value: string): FormulaDelimiterKind | null => {
  if (value === '(' || value === ')') return 'paren';
  if (value === '{' || value === '}') return 'brace';
  if (value === '[' || value === ']') return 'bracket';
  return null;
};

const isOpeningDelimiter = (value: string): boolean =>
  value === '(' || value === '{' || value === '[';

const isClosingDelimiter = (value: string): boolean =>
  value === ')' || value === '}' || value === ']';

const delimiterMatches = (kind: FormulaDelimiterKind, value: string): boolean =>
  (kind === 'paren' && value === ')') ||
  (kind === 'brace' && value === '}') ||
  (kind === 'bracket' && value === ']');

const argumentSpansFor = (call: FunctionCallRecord, end: number): FormulaSelectionRange[] => {
  const spans: FormulaSelectionRange[] = [];
  let start = call.openParen + 1;
  for (const separator of call.separators) {
    spans.push({ start, end: separator });
    start = separator + 1;
  }
  spans.push({ start, end });
  return spans;
};

const activeArgumentFor = (separators: readonly number[], caret: number): number => {
  let index = 0;
  for (const separator of separators) {
    if (caret <= separator) break;
    index += 1;
  }
  return index;
};

/**
 * Find the live-known function call containing `caret` without rewriting the
 * formula text. Every returned offset is a JavaScript UTF-16 offset and every
 * range is half-open, so consumers can splice the original source verbatim.
 */
export function findFunctionCallAtCaret(
  text: string,
  caret: number,
  resolveKnownName: (rawName: string) => string | null,
  listSeparator?: string,
): FunctionCallSpan | null {
  if (!text.startsWith('=') || !Number.isInteger(caret) || caret < 0 || caret > text.length) {
    return null;
  }

  const calls: FunctionCallRecord[] = [];
  const stack: FormulaDelimiter[] = [];
  const separator = formulaListSeparator(listSeparator);
  let inDoubleQuote = false;
  let inSingleQuote = false;

  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i] ?? '';
    const next = text[i + 1] ?? '';

    if (inDoubleQuote) {
      if (ch === '"') {
        if (next === '"') i += 1;
        else inDoubleQuote = false;
      }
      continue;
    }

    if (inSingleQuote) {
      if (ch === "'") {
        if (next === "'") i += 1;
        else inSingleQuote = false;
      }
      continue;
    }

    // Structured-reference headers are their own lexical mode. In that mode
    // apostrophe escapes the following bracket/operator character rather than
    // opening a sheet-name quote; this mirrors the formula argument scanner.
    const top = stack[stack.length - 1];
    if (top?.kind === 'bracket') {
      if (ch === '[') {
        stack.push({ kind: 'bracket', call: null });
      } else if (ch === ']') {
        stack.pop();
      } else if (ch === "'" && "[]#'@".includes(next)) {
        i += 1;
      }
      continue;
    }

    if (ch === '"') {
      inDoubleQuote = true;
      continue;
    }
    if (ch === "'") {
      inSingleQuote = true;
      continue;
    }

    if (isOpeningDelimiter(ch)) {
      const kind = delimiterKindFor(ch);
      if (!kind) continue;
      let call: FunctionCallRecord | null = null;
      if (kind === 'paren') {
        const name = functionNameBeforeParen(text, i);
        const inStructuredReference = stack.some((entry) => entry.kind === 'bracket');
        if (name && !inStructuredReference) {
          call = {
            rawName: text.slice(name.start, name.end),
            name,
            openParen: i,
            closeParen: null,
            separators: [],
          };
          calls.push(call);
        }
      }
      stack.push({ kind, call });
      continue;
    }

    if (isClosingDelimiter(ch)) {
      const kind = delimiterKindFor(ch);
      const open = stack[stack.length - 1];
      if (!kind || !open || !delimiterMatches(open.kind, ch)) return null;
      stack.pop();
      if (open.call) open.call.closeParen = i;
      continue;
    }

    if (ch === separator && top?.kind === 'paren' && top.call) {
      top.call.separators.push(i);
    }
  }

  const knownCalls: FunctionCallSpan[] = [];
  for (const call of calls) {
    let canonicalName: string | null = null;
    try {
      canonicalName = resolveKnownName(call.rawName);
    } catch {
      canonicalName = null;
    }
    if (!canonicalName) continue;
    const closeParen = call.closeParen;
    const callEnd = closeParen === null ? text.length : closeParen + 1;
    knownCalls.push({
      rawName: call.rawName,
      canonicalName,
      name: { ...call.name },
      call: { start: call.name.start, end: callEnd },
      openParen: call.openParen,
      closeParen,
      argumentSpans: argumentSpansFor(call, closeParen ?? text.length),
      activeArgumentIndex: activeArgumentFor(call.separators, caret),
      complete: closeParen !== null,
      safeToComplete:
        closeParen !== null ||
        (!inDoubleQuote && !inSingleQuote && stack[stack.length - 1]?.call === call),
    });
  }

  const containing = knownCalls.filter((call) => {
    const end = call.closeParen ?? text.length;
    return caret >= call.name.start && caret <= end;
  });
  if (containing.length > 0) {
    containing.sort((a, b) => b.name.start - a.name.start || a.call.end - b.call.end);
    return containing[0] ?? null;
  }

  // A just-closed top-level call remains selectable at its one-past-close
  // boundary. If it is nested, the enclosing call was already selected above.
  const justClosed = knownCalls.filter(
    (call) => call.closeParen !== null && caret === call.closeParen + 1,
  );
  justClosed.sort((a, b) => b.name.start - a.name.start || a.call.end - b.call.end);
  return justClosed[0] ?? null;
}

/**
 * Resolve the selection range for a double-click inside a formula editor at
 * probe offset `probe`:
 *  - the function-name identifier when the probe sits on a name followed by
 *    `(`;
 *  - otherwise the enclosing call argument (comma/paren-delimited at its own
 *    nesting depth, trimmed of surrounding whitespace) — so a range like
 *    `F4:F8` is selected as a whole rather than split at the colon;
 *  - null when the probe is at the top level, so the caller can fall back to
 *    the browser's native word selection.
 */
export function dblClickRange(
  formula: string,
  probe: number,
  listSeparator?: string,
): FormulaSelectionRange | null {
  const n = formula.length;
  if (n === 0) return null;
  const p = Math.max(0, Math.min(probe, n));

  const fnName = functionNameRangeAt(formula, p);
  if (fnName) return fnName;

  // Single forward pass — tracks strings and every nested delimiter so
  // separators inside quoted, structured, or array arguments don't become
  // argument boundaries.
  let quote: '"' | "'" | null = null;
  const separator = formulaListSeparator(listSeparator);
  const stack: { kind: 'paren' | 'brace' | 'bracket'; sep: number }[] = [];
  let probeCallIndex = -1;
  let probeSep = -1;
  for (let i = 0; i <= n; i += 1) {
    if (i === p) {
      probeCallIndex = -1;
      for (let j = stack.length - 1; j >= 0; j -= 1) {
        if (stack[j]?.kind === 'paren') {
          probeCallIndex = j;
          break;
        }
      }
      if (probeCallIndex < 0) return null; // top level
      probeSep = stack[probeCallIndex]?.sep ?? -1;
    }
    if (i === n) break;
    const ch = formula[i] ?? '';
    const top = stack[stack.length - 1];
    if (top?.kind === 'bracket') {
      if (ch === '[') {
        stack.push({ kind: 'bracket', sep: i });
        continue;
      }
      if (ch === ']') {
        stack.pop();
        continue;
      }
      // Structured-reference headers use apostrophes to escape [, ], #, @,
      // and apostrophe itself. This is distinct from a quoted sheet name.
      if (ch === "'" && "[]#'@".includes(formula[i + 1] ?? '')) i += 1;
      continue;
    }
    if (quote) {
      if (ch === quote && formula[i + 1] === quote) {
        i += 1;
      } else if (ch === quote) {
        quote = null;
      }
      continue;
    }
    if (ch === '"' || ch === "'") {
      quote = ch;
      continue;
    }
    if (ch === '(' || ch === '{' || ch === '[') {
      stack.push({ kind: ch === '(' ? 'paren' : ch === '{' ? 'brace' : 'bracket', sep: i });
    } else if (ch === ')' || ch === '}' || ch === ']') {
      const kind = ch === ')' ? 'paren' : ch === '}' ? 'brace' : 'bracket';
      if (probeCallIndex >= 0 && stack.length - 1 === probeCallIndex && kind === 'paren') {
        return trimmedRange(formula, probeSep + 1, i);
      }
      stack.pop();
    } else if (ch === separator) {
      if (probeCallIndex >= 0 && stack.length - 1 === probeCallIndex) {
        return trimmedRange(formula, probeSep + 1, i);
      }
      const top = stack[stack.length - 1];
      if (top?.kind === 'paren') top.sep = i;
    }
  }
  // Unclosed enclosing paren — extend the argument to the end of the formula.
  if (probeCallIndex >= 0) return trimmedRange(formula, probeSep + 1, n);
  return null;
}
