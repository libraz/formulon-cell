import { formatA1Cell } from '../../engine/address.js';
import { formulaTextLiteral } from '../../engine/value.js';
import type { WorkbookHandle } from '../../engine/workbook-handle.js';
import type { ConditionalRule } from '../../store/store.js';

/** Convert an engine conditional-formula result using the same truthiness
 * contract as the WASM API: only a successful non-zero number or TRUE bool
 * matches. Text, blank, errors, and failed calls do not match. */
export function nativeConditionalFormulaPasses(
  wb: WorkbookHandle,
  sheet: number,
  row: number,
  col: number,
  formula: string,
  anchorRow: number,
  anchorCol: number,
): boolean {
  try {
    const result = wb.evaluateConditionalFormula(
      { sheet, row, col },
      { row: anchorRow, col: anchorCol },
      formula,
    );
    return result === true;
  } catch {
    // A capability-enabled engine must not silently switch to the local
    // evaluator after an error: the two evaluators can have different
    // locale, reference, and function semantics.
    return false;
  }
}

/** Encode a cell-value boundary as an expression operand. Formula-valued
 * boundaries are kept as expressions; all other strings are quoted so a
 * localized text boundary remains text under the engine's profile. */
function nativeBoundaryOperand(value: number | string): string | null {
  if (typeof value === 'number') {
    return Number.isFinite(value) ? String(value) : null;
  }
  const trimmed = value.trim();
  if (trimmed.startsWith('=')) {
    const expression = trimmed.slice(1).trim();
    return expression === '' ? null : `(${expression})`;
  }
  return formulaTextLiteral(value);
}

/** Build the native formula for a cell-value rule. The left operand is the
 * range's top-left A1 reference so the engine can shift it to each target
 * cell using its conditional-formula anchor semantics. */
export function nativeCellValueFormula(
  rule: Extract<ConditionalRule, { kind: 'cell-value' }>,
): string | null {
  const left = formatA1Cell(rule.range.r0, rule.range.c0);
  const a = nativeBoundaryOperand(rule.a);
  if (!a) return null;
  if (rule.op !== 'between' && rule.op !== 'not-between') {
    return `=${left}${rule.op}${a}`;
  }
  const b = rule.b === undefined ? null : nativeBoundaryOperand(rule.b);
  if (!b) return null;
  const between = `OR(AND(${left}>=${a},${left}<=${b}),AND(${left}>=${b},${left}<=${a}))`;
  return rule.op === 'between' ? `=${between}` : `=NOT(${between})`;
}

export function nativeCellValuePasses(
  wb: WorkbookHandle,
  sheet: number,
  row: number,
  col: number,
  rule: Extract<ConditionalRule, { kind: 'cell-value' }>,
  formula: string,
): boolean {
  return nativeConditionalFormulaPasses(wb, sheet, row, col, formula, rule.range.r0, rule.range.c0);
}
