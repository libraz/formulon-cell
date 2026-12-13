/** Goal Seek secant search on a scratch workbook and the proof-guarded commit. */
import type { Addr, CellValue } from '../engine/types.js';
import { type CellSnapshot, WorkbookHandle } from '../engine/workbook-handle.js';
import type { SpreadsheetInstance } from '../mount/types.js';
import { sameAddr } from '../store/direct-format.js';
import { dataIntent, isFiniteNumber } from './mac-data-request.js';
import { failure, type MacDataResult, success, thrownReason } from './mac-data-result.js';
import { sameSavedWorkbook } from './saved-workbook-proof.js';

export const MAX_GOAL_SEEK_ITERATIONS = 100;
/** Desktop default Maximum Change: Goal Seek stops once |formula - target| is below it. */
const GOAL_SEEK_MAX_CHANGE = 0.001;
/** First trial offset, as a fraction of |x0| (1 when x0 is 0). When neither
 * side helps, the search walks down from x0 by this step doubled, up to 2^25. */
const GOAL_SEEK_PROBE = 0.01;
const GOAL_SEEK_PROBE_DOUBLINGS = 25;
/** Secant steps are capped at this fraction of the scale, doubling per step. */
const GOAL_SEEK_STEP_LIMIT = 0.1;
/** Measured on desktop: a search that never improves ends at the step limit
 * 0.1 * 2^48, i.e. after 49 steps past the first trial. */
const GOAL_SEEK_SEARCH_STEPS = 49;

export interface GoalSeekRequest {
  readonly formulaCell: Addr;
  readonly targetValue: number;
  readonly changingCell: Addr;
  readonly tolerance?: number;
  readonly maxIterations?: number;
}

export interface GoalSeekSolution {
  readonly changingValue: number;
  readonly formulaValue: number;
  readonly iterations: number;
  /** False when the iteration stopped without reaching the target; the last
   *  iterate is still the value the desktop app leaves in the cell. */
  readonly converged: boolean;
}

interface GoalSeekProof {
  readonly sourceBytes: Uint8Array;
  readonly formulaCell: Addr;
  readonly changingCell: Addr;
  readonly targetValue: number;
  readonly tolerance: number | undefined;
  readonly maxIterations: number | undefined;
  readonly solution: GoalSeekSolution;
}

const goalSeekProofs = new WeakMap<GoalSeekSolution, GoalSeekProof>();

const sameCellValue = (a: CellValue, b: CellValue): boolean => {
  if (a.kind !== b.kind) return false;
  switch (a.kind) {
    case 'blank':
      return true;
    case 'number':
      return b.kind === 'number' && Object.is(a.value, b.value);
    case 'bool':
      return b.kind === 'bool' && a.value === b.value;
    case 'text':
      return b.kind === 'text' && a.value === b.value;
    case 'error':
      return b.kind === 'error' && a.code === b.code && a.text === b.text;
  }
};

export const sameSnapshot = (a: CellSnapshot, b: CellSnapshot): boolean =>
  sameAddr(a.addr, b.addr) && a.formula === b.formula && sameCellValue(a.value, b.value);

export const cellSnapshot = (wb: WorkbookHandle, addr: Addr): CellSnapshot => ({
  addr,
  value: wb.getValue(addr),
  formula: wb.cellFormula(addr),
});

export const cellPatchFromSnapshot = (snapshot: CellSnapshot) => ({
  addr: snapshot.addr,
  value: snapshot.value,
  formula: snapshot.formula,
});

const formulaNumber = (wb: WorkbookHandle, addr: Addr): number | null => {
  const value = wb.getValue(addr);
  return isFiniteNumber(value) ? value.value : null;
};

const registerGoalSeekSolution = (
  request: GoalSeekRequest,
  sourceBytes: Uint8Array,
  solution: GoalSeekSolution,
): MacDataResult<GoalSeekSolution> => {
  goalSeekProofs.set(solution, {
    sourceBytes: new Uint8Array(sourceBytes),
    formulaCell: { ...request.formulaCell },
    changingCell: { ...request.changingCell },
    targetValue: request.targetValue,
    tolerance: request.tolerance,
    maxIterations: request.maxIterations,
    solution,
  });
  return success(solution);
};

/** Goal Seek runs entirely on a scratch workbook created from the latest
 * saved bytes. The live handle is only touched by the final controller
 * command after the caller has rechecked the source snapshots. */
export async function solveMacGoalSeek(
  instance: SpreadsheetInstance,
  request: GoalSeekRequest,
): Promise<MacDataResult<GoalSeekSolution>> {
  const { workbook: wb } = instance;
  if (!Number.isFinite(request.targetValue)) return failure('invalid', 'targetNotFinite');
  if (sameAddr(request.formulaCell, request.changingCell)) {
    return failure('invalid', 'sameCell');
  }
  const formula = wb.cellFormula(request.formulaCell);
  if (!formula) return failure('invalid', 'noFormula');
  if (wb.cellFormula(request.changingCell) !== null) {
    return failure('invalid', 'changingHasFormula');
  }
  const changing = wb.getValue(request.changingCell);
  if (!(changing.kind === 'blank' || isFiniteNumber(changing))) {
    return failure('invalid', 'changingNotNumeric');
  }
  const authorization = dataIntent(
    instance,
    'valueEdit',
    [request.changingCell],
    'mac.data.goalSeek',
  );
  if (!authorization.allowed) return failure('rejected', 'notEditable', authorization);

  let scratch: WorkbookHandle | null = null;
  try {
    const sourceBytes = new Uint8Array(wb.save({ snapshot: true }));
    // The scratch book calculates under the profile of the book it copies.
    const profile = wb.spreadsheetProfileId();
    scratch = await WorkbookHandle.loadBytes(sourceBytes, {
      preferStub: wb.isStub,
      ...(profile
        ? {
            locale: profile.slice(profile.indexOf('-') + 1),
            platform: profile.startsWith('mac-') ? ('mac' as const) : ('default' as const),
          }
        : {}),
    });
    // A workbook in Manual calculation mode can carry stale cached results in
    // its saved bytes. Goal Seek always starts from a fresh calculation and
    // explicitly recalculates every trial for the same reason.
    scratch.recalc();
    if (scratch.cellFormula(request.formulaCell) !== formula) {
      return failure('unsupported', 'scratchUnsupported');
    }
    const initial = changing.kind === 'number' ? changing.value : 0;
    const tolerance = request.tolerance ?? GOAL_SEEK_MAX_CHANGE;
    if (!Number.isFinite(tolerance) || tolerance < 0) {
      return failure('invalid', 'invalidTolerance');
    }
    const requestedIterations = request.maxIterations ?? MAX_GOAL_SEEK_ITERATIONS;
    if (!Number.isFinite(requestedIterations) || requestedIterations < 1) {
      return failure('invalid', 'invalidIterations');
    }
    const maxIterations = Math.max(
      1,
      Math.min(MAX_GOAL_SEEK_ITERATIONS, Math.trunc(requestedIterations)),
    );
    // Returns the formula value for a trial changing value, or null when the
    // trial or the result is not a finite number.
    const evaluate = (value: number): number | null => {
      if (!Number.isFinite(value)) return null;
      scratch?.applyCellPatchAtomic([
        { addr: request.changingCell, value: { kind: 'number', value }, formula: null },
      ]);
      scratch?.recalc();
      return formulaNumber(scratch as WorkbookHandle, request.formulaCell);
    };
    const finish = (
      changingValue: number,
      formulaValue: number,
      iterations: number,
      converged: boolean,
    ): MacDataResult<GoalSeekSolution> =>
      registerGoalSeekSolution(request, sourceBytes, {
        changingValue,
        formulaValue,
        iterations,
        converged,
      });

    const initialValue = evaluate(initial);
    if (initialValue === null) return failure('invalid', 'nonFiniteResult');
    const target = request.targetValue;
    if (Math.abs(initialValue - target) < tolerance) return finish(initial, initialValue, 0, true);
    // Desktop Goal Seek is a secant search scaled by s = |x0| (1 when x0 is
    // 0): a first trial s/100 away, then secant steps capped at s/10 with the
    // cap doubling per step. A trial is kept when it lowers |residual| or
    // crosses the target; otherwise the half step is tried, and failing that
    // the search widens from the last kept point by the doubling cap.
    const scale = initial === 0 ? 1 : Math.abs(initial);
    const probe = GOAL_SEEK_PROBE * scale;
    const firstLimit = GOAL_SEEK_STEP_LIMIT * scale;
    const initialResidual = initialValue - target;
    const improves = (next: number | null, residual: number): next is number => {
      if (next === null) return false;
      const r = next - target;
      return Math.abs(r) < Math.abs(residual) || r > 0 !== residual > 0;
    };
    // The last finite trial is what the desktop app leaves in the cell.
    let lastX = initial;
    let lastValue = initialValue;
    const trial = (candidate: number): number | null => {
      const next = evaluate(candidate);
      if (next !== null) {
        lastX = candidate;
        lastValue = next;
      }
      return next;
    };
    const finishLast = (iterations: number): MacDataResult<GoalSeekSolution> =>
      finish(lastX, lastValue, iterations, false);

    let first: number | null = null;
    let firstValue = 0;
    let iterations = 1;
    for (const candidate of [initial + probe, initial - probe]) {
      const next = trial(candidate);
      if (improves(next, initialResidual)) {
        first = candidate;
        firstValue = next;
        break;
      }
    }
    for (let doublings = 1; first === null && doublings <= GOAL_SEEK_PROBE_DOUBLINGS; doublings++) {
      const candidate = initial - probe * 2 ** doublings;
      const next = trial(candidate);
      iterations += 1;
      if (improves(next, initialResidual)) {
        first = candidate;
        firstValue = next;
      }
    }
    if (first === null) return finishLast(iterations);
    if (Math.abs(firstValue - target) < tolerance)
      return finish(first, firstValue, iterations, true);

    const direction = first > initial ? 1 : -1;
    let previous = initial;
    let previousResidual = initialResidual;
    let x = first;
    let value = firstValue;
    let limit = firstLimit;
    // While every step is capped in the first trial's direction, positions are
    // measured from the first trial, as the desktop app does.
    let walking = true;
    let widening = 0;
    const steps = Math.min(GOAL_SEEK_SEARCH_STEPS, maxIterations - iterations);
    for (let step = 0; step < steps; step += 1) {
      iterations += 1;
      const residual = value - target;
      let candidate: number;
      if (widening !== 0) {
        candidate = x + widening * limit;
        limit *= 2;
        const next = trial(candidate);
        if (improves(next, residual)) {
          widening = 0;
          previous = x;
          previousResidual = residual;
          x = candidate;
          value = next;
          if (Math.abs(value - target) < tolerance) return finish(x, value, iterations, true);
        }
        continue;
      }
      let delta =
        residual === previousResidual
          ? -direction * Number.POSITIVE_INFINITY
          : -residual * ((x - previous) / (residual - previousResidual));
      const capped = Math.abs(delta) > limit;
      if (capped) delta = Math.sign(delta) * limit;
      if (capped && walking && Math.sign(delta) === direction) {
        candidate = first + direction * (2 * limit - firstLimit);
      } else {
        walking = false;
        candidate = x + delta;
      }
      limit *= 2;
      let next = trial(candidate);
      if (!improves(next, residual)) {
        walking = false;
        const half = x + (candidate - x) / 2;
        const halfValue = evaluate(half);
        if (!improves(halfValue, residual)) {
          widening = candidate > x ? 1 : -1;
          continue;
        }
        candidate = half;
        next = halfValue;
      }
      previous = x;
      previousResidual = residual;
      x = candidate;
      value = next;
      if (Math.abs(value - target) < tolerance) return finish(x, value, iterations, true);
    }
    return finishLast(iterations);
  } catch (error) {
    return failure('invalid', 'failed', thrownReason(error));
  } finally {
    scratch?.dispose();
  }
}

/** Apply a Goal Seek result (converged or the last iterate) exactly once through the interaction
 * controller. The controller rechecks protection/restrictions and creates the
 * real one-step undo/redo intent. */
export function commitMacGoalSeek(
  instance: SpreadsheetInstance,
  request: GoalSeekRequest,
  solution: GoalSeekSolution,
  formulaSnapshot: CellSnapshot,
  changingSnapshot: CellSnapshot,
): MacDataResult<void> {
  const currentFormula = cellSnapshot(instance.workbook, request.formulaCell);
  const currentChanging = cellSnapshot(instance.workbook, request.changingCell);
  if (
    !sameSnapshot(currentFormula, formulaSnapshot) ||
    !sameSnapshot(currentChanging, changingSnapshot)
  ) {
    return failure('stale', 'stale');
  }
  const proof = goalSeekProofs.get(solution);
  if (
    !proof ||
    !sameAddr(proof.formulaCell, request.formulaCell) ||
    !sameAddr(proof.changingCell, request.changingCell) ||
    !Object.is(proof.targetValue, request.targetValue) ||
    !Object.is(proof.tolerance, request.tolerance) ||
    !Object.is(proof.maxIterations, request.maxIterations) ||
    !Object.is(proof.solution.changingValue, solution.changingValue) ||
    !Object.is(proof.solution.formulaValue, solution.formulaValue) ||
    !Object.is(proof.solution.iterations, solution.iterations) ||
    proof.solution.converged !== solution.converged
  ) {
    return failure('stale', 'stale');
  }
  let currentBytes: Uint8Array;
  try {
    currentBytes = instance.workbook.save({ snapshot: true });
  } catch {
    return failure('stale', 'stale');
  }
  if (!sameSavedWorkbook(proof.sourceBytes, currentBytes)) {
    return failure('stale', 'stale');
  }
  const result = instance.commands.execute({
    type: 'cellBatch',
    operation: 'valueEdit',
    origin: 'ribbon',
    commandId: 'mac.data.goalSeek',
    changes: [
      {
        addr: request.changingCell,
        value: { kind: 'number', value: solution.changingValue },
        formula: null,
      },
    ],
  });
  return result.status === 'applied'
    ? success(undefined)
    : failure('rejected', 'writeFailed', result.rejections[0]);
}
