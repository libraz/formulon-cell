import type { FormulonError, StatusCode } from '@libraz/formulon';

/** True for an error the engine threw. Matched by name so errors from the
 *  stub engine and from any copy of the engine package are recognised. */
export function isFormulonError(e: unknown): e is FormulonError {
  return e instanceof Error && e.name === 'FormulonError';
}

/** The engine status code of `e`, or null when `e` is not an engine error. */
export function formulonErrorCode(e: unknown): StatusCode | null {
  return isFormulonError(e) ? e.code : null;
}

/** True for an engine error raised by the calculation that followed an edit the engine kept. */
export function isEditApplied(e: unknown): boolean {
  return isFormulonError(e) && /(?:^|\s)edit=applied(?:\s|$)/.test(e.context ?? '');
}

/** True for an engine error that left the workbook unchanged: a refusal, not a failed calculation. */
const isRefusal = (e: unknown): e is FormulonError => isFormulonError(e) && !isEditApplied(e);

/** `call()`, or `fallback` when the engine refuses it; any other error propagates, including
 *  a calculation failure after an applied edit. For reads: an engine edit goes through
 *  `orFallbackEdit`. */
export function orFallback<T, F>(fallback: F, call: () => T): T | F {
  try {
    return call();
  } catch (e) {
    if (!isRefusal(e)) throw e;
    return fallback;
  }
}

/** `orFallback` for a call that edits the workbook: the write hook runs first. */
export function orFallbackEdit<T, F>(fallback: F, edit: () => T): T | F {
  beforeWrite?.();
  return orFallback(fallback, edit);
}

/** Outcome of an engine write: `status` is the engine code, or null when no engine call was made. */
export type WriteResult = { ok: true } | { ok: false; status: StatusCode | null };

let beforeWrite: (() => void) | null = null;

/** Runs `fn` with `hook` called before each engine write made through `attemptWrite`,
 *  `attemptWriteStatus` and `orFallbackEdit`; an inner scope's hook replaces the outer one until it
 *  returns. */
export function withWriteHook<T>(hook: () => void, fn: () => T): T {
  const outer = beforeWrite;
  beforeWrite = hook;
  try {
    return fn();
  } finally {
    beforeWrite = outer;
  }
}

/** `write()` as `{ ok: true }`, or the engine status when it refuses; any other error propagates,
 *  including a calculation failure after an applied edit, which is not a refusal. */
export function attemptWriteStatus(write: () => void): WriteResult {
  beforeWrite?.();
  try {
    write();
    return { ok: true };
  } catch (e) {
    if (!isRefusal(e)) throw e;
    return { ok: false, status: e.code };
  }
}

/** `write()` as `true`, or `false` when the engine refuses it; any other error propagates, as for
 *  `attemptWriteStatus`. */
export function attemptWrite(write: () => void): boolean {
  return attemptWriteStatus(write).ok;
}
