import { excelSerialFromDate, excelSerialToDate } from '../format/date-serial.js';
import {
  retargetTextSeries,
  sameTextSeries,
  type TextSeriesAtom,
  textSeriesAtom,
  textSeriesValue,
} from './autofill-series.js';

/** Turns one source line into an AutoFill series projection (linear/growth trends, dates, text lists). */
export interface SourceCell {
  row: number;
  col: number;
  formula: string | null;
  numeric: number | null;
  text: string | null;
  bool: boolean | null;
  errorCode: number | null;
  blank: boolean;
  /** Number format family: dates step by days or months, times by hours. */
  dateKind: 'date' | 'time' | null;
  /** The number format shows a time of day next to the date. */
  hasTime?: boolean;
}

export interface SeriesProjection {
  /** Project the value at extension index `i` (1-based; 1 = first cell beyond
   *  source in the fill direction). Returns null when no value should be written. */
  at(i: number): ProjectedCell | null;
}

type ProjectedCell =
  | { kind: 'number'; value: number }
  | { kind: 'text'; value: string }
  | { kind: 'bool'; value: boolean }
  | { kind: 'error'; code: number }
  | { kind: 'formula'; formula: string; source: SourceCell }
  | { kind: 'blank' };

export type DateFillUnit = 'days' | 'weekdays' | 'months' | 'years';

export interface ProjectionContext {
  locale: string | undefined;
  /** The user's custom lists, which text series follow after the built-in ones. */
  userLists?: readonly (readonly string[])[];
  /** Workbook date system the source serials are read in. */
  date1904: boolean;
  dateUnit?: DateFillUnit;
  /** Fill Series: a lone number steps by one instead of repeating. */
  series?: boolean;
  /** Growth trend: numbers extend along a least-squares exponential fit. */
  growth?: boolean;
  /** -1 when filling up or left, where the line arrives reversed. */
  sign: 1 | -1;
}

const serialToDate = (serial: number, date1904: boolean): Date =>
  excelSerialToDate(serial, date1904) ?? new Date(Number.NaN);

/** The date as a number cell, or null when the date system cannot hold it. */
const dateCell = (date: Date, fraction: number, date1904: boolean): ProjectedCell | null => {
  const value = Math.floor(excelSerialFromDate(date, date1904) ?? Number.NaN) + fraction;
  return Number.isFinite(value) ? { kind: 'number', value } : null;
};

const daysInMonth = (year: number, month: number): number =>
  new Date(Date.UTC(year, month + 1, 0)).getUTCDate();

const isMonthEnd = (d: Date): boolean =>
  d.getUTCDate() === daysInMonth(d.getUTCFullYear(), d.getUTCMonth());

const addMonthsClamped = (date: Date, months: number, endOfMonth = false): Date => {
  const first = new Date(Date.UTC(date.getUTCFullYear(), date.getUTCMonth() + months, 1));
  const maxDay = daysInMonth(first.getUTCFullYear(), first.getUTCMonth());
  const day = endOfMonth ? maxDay : Math.min(date.getUTCDate(), maxDay);
  return new Date(Date.UTC(first.getUTCFullYear(), first.getUTCMonth(), day));
};

const addWeekdays = (date: Date, weekdays: number): Date => {
  const next = new Date(date.getTime());
  let remaining = weekdays;
  const step = remaining < 0 ? -1 : 1;
  while (remaining !== 0) {
    next.setUTCDate(next.getUTCDate() + step);
    const dow = next.getUTCDay();
    if (dow !== 0 && dow !== 6) remaining -= step;
  }
  return next;
};

const monthIndex = (d: Date): number => d.getUTCFullYear() * 12 + d.getUTCMonth();

/** Dates a constant number of months apart that share a day of the month (or are all month ends). */
function monthSeries(dates: Date[]): { monthStep: number; endOfMonth: boolean } | null {
  const months = dates.slice(1).map((d, i) => monthIndex(d) - monthIndex(dates[i] as Date));
  const monthStep = months[0] ?? 0;
  const endOfMonth = dates.every(isMonthEnd);
  const aligned =
    endOfMonth || dates.every((d) => d.getUTCDate() === (dates[0] as Date).getUTCDate());
  return monthStep !== 0 && months.every((m) => m === monthStep) && aligned
    ? { monthStep, endOfMonth }
    : null;
}

const allEqual = (xs: readonly number[]): boolean =>
  xs.every((x) => Math.abs(x - (xs[0] ?? 0)) < 1e-9);

/**
 * Auto Fill Options' explicit date units. One seed steps from itself; several seeds step each
 * by the unit (a week of weekdays per cycle), repeat when they are irregular, or fall back to
 * the default series for days and for month-aligned dates.
 */
function buildDateUnitProjection(
  line: SourceCell[],
  unit: DateFillUnit,
  sign: 1 | -1,
  date1904: boolean,
): SeriesProjection | null {
  if (line.length === 0 || !line.every((c) => c.numeric !== null && c.formula === null)) {
    return null;
  }
  const copy = (): SeriesProjection => ({
    at: (i) => projectedCell(line[(i - 1) % line.length]),
  });
  // Time-of-day values are not dates: the date units leave them as they are.
  if (line.every((c) => c.dateKind !== 'date' && Math.abs(c.numeric ?? 0) < 1)) return copy();
  if (line.length > 1) {
    if (unit === 'days') return null;
    const values = line.map((c) => c.numeric ?? 0);
    const dates = values.map((v) => serialToDate(v, date1904));
    if (unit === 'months' && monthSeries(dates)) return null;
    // Seeds on different days of the month: each block moves one unit, and the later seeds keep
    // their day offsets from the first seed, measured from an unclamped anchor.
    const dayOf = (d: Date): number =>
      Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
    const regularYears = (): boolean => {
      const years = dates.map((x) => x.getUTCFullYear());
      return unit === 'years' && allEqual(years.slice(1).map((y, i) => y - (years[i] ?? 0)));
    };
    const first = (sign < 0 ? dates[dates.length - 1] : dates[0]) as Date;
    const mixedDays =
      (unit === 'months' || regularYears()) &&
      !dates.every(isMonthEnd) &&
      !dates.every((d) => d.getUTCDate() === first.getUTCDate());
    if (mixedDays) {
      return {
        at: (i) => {
          const slot = (i - 1) % line.length;
          const cell = line[slot] as SourceCell;
          const date = dates[slot] as Date;
          const shift =
            (Math.floor((i - 1) / line.length) + 1) * sign * (unit === 'months' ? 1 : 12);
          const fraction = cell.dateKind === 'date' ? 0 : (cell.numeric ?? 0) % 1;
          if (date === first) {
            return dateCell(addMonthsClamped(first, shift, isMonthEnd(first)), fraction, date1904);
          }
          const anchor = Date.UTC(
            first.getUTCFullYear(),
            first.getUTCMonth() + shift,
            first.getUTCDate(),
          );
          return dateCell(new Date(anchor + dayOf(date) - dayOf(first)), fraction, date1904);
        },
      };
    }
    const gaps = (xs: readonly number[]): number[] => xs.slice(1).map((x, i) => x - (xs[i] ?? 0));
    const regular =
      unit === 'weekdays'
        ? allEqual(gaps(values))
        : allEqual(gaps(dates.map(unit === 'months' ? monthIndex : (d) => d.getUTCFullYear())));
    if (!regular) {
      return {
        at: (i) => {
          const cell = line[(i - 1) % line.length] as SourceCell;
          return cell.dateKind === 'date'
            ? { kind: 'number', value: Math.floor(cell.numeric ?? 0) }
            : projectedCell(cell);
        },
      };
    }
    return {
      at: (i) => {
        const cell = line[(i - 1) % line.length] as SourceCell;
        const date = dates[(i - 1) % line.length] as Date;
        const cycle = (Math.floor((i - 1) / line.length) + 1) * sign;
        const fraction = cell.dateKind === 'date' ? 0 : (cell.numeric ?? 0) % 1;
        const stepped =
          unit === 'weekdays'
            ? addWeekdays(date, cycle * 5)
            : addMonthsClamped(date, unit === 'months' ? cycle : cycle * 12, isMonthEnd(date));
        return dateCell(stepped, fraction, date1904);
      },
    };
  }
  const lastCell = line[line.length - 1] as SourceCell;
  const last = lastCell.numeric ?? 0;
  // An explicit unit on a date-time drops the time of day from the filled cells.
  const fraction = lastCell.dateKind === 'date' ? 0 : last - Math.floor(last);
  const lastDate = serialToDate(last, date1904);
  return {
    at: (i) => {
      const step = i * sign;
      if (unit === 'days') return { kind: 'number', value: Math.floor(last) + fraction + step };
      const date =
        unit === 'weekdays'
          ? addWeekdays(lastDate, step)
          : addMonthsClamped(
              lastDate,
              unit === 'months' ? step : step * 12,
              unit === 'months' && isMonthEnd(lastDate),
            );
      return dateCell(date, fraction, date1904);
    },
  };
}

/** Least-squares line through `ys` at x = 0..n-1, as AutoFill extends a trend. */
const linearFit = (ys: readonly number[]): ((x: number) => number) => {
  const n = ys.length;
  const meanX = (n - 1) / 2;
  const meanY = ys.reduce((sum, y) => sum + y, 0) / n;
  let covariance = 0;
  let variance = 0;
  ys.forEach((y, x) => {
    covariance += (x - meanX) * (y - meanY);
    variance += (x - meanX) ** 2;
  });
  const slope = variance === 0 ? 0 : covariance / variance;
  return (x) => meanY + slope * (x - meanX);
};

/** Least-squares exponential y = b * m^x through `ys`; non-positive values fit to 0. */
const growthFit = (ys: readonly number[]): ((x: number) => number) => {
  if (ys.some((y) => !(y > 0))) return () => 0;
  const line = linearFit(ys.map(Math.log));
  return (x) => Math.exp(line(x));
};

/** A run of consecutive source cells that extend as one series. `at(x)` is the
 *  value at series position x, where the source occupies 0..length-1. */
interface Run {
  length: number;
  at(x: number): ProjectedCell | null;
}

const copyRun = (cells: SourceCell[]): Run => ({
  length: cells.length,
  at: (x) => projectedCell(cells[x % cells.length]),
});

/** Dates with one day of the month (or all month ends) step by months; dates a
 *  whole number of days apart step by days; any other dates repeat. */
function dateRun(source: SourceCell[], ctx: ProjectionContext): Run {
  // A date-only format works on the day, whatever time of day the value carries.
  const cells = source.map((c) =>
    c.dateKind === 'date' && !c.hasTime ? { ...c, numeric: Math.floor(c.numeric ?? 0) } : c,
  );
  const values = cells.map((c) => c.numeric ?? 0);
  const k = values.length;
  const first = values[0] ?? 0;
  if (k === 1) {
    const unit = cells[0]?.dateKind === 'time' ? 1 / 24 : 1;
    return { length: 1, at: (x) => ({ kind: 'number', value: first + ctx.sign * x * unit }) };
  }
  if (cells[0]?.dateKind === 'time') {
    const trend = linearFit(values);
    return { length: k, at: (x) => ({ kind: 'number', value: trend(x) }) };
  }
  const dates = values.map((v) => serialToDate(v, ctx.date1904));
  const series = monthSeries(dates);
  if (series) {
    const anchor = dates[0] as Date;
    const fraction = first - Math.floor(first);
    return {
      length: k,
      at: (x) =>
        dateCell(
          addMonthsClamped(anchor, series.monthStep * x, series.endOfMonth),
          fraction,
          ctx.date1904,
        ),
    };
  }
  const gaps = values.slice(1).map((v, i) => v - (values[i] ?? 0));
  if (cells.every((c) => c.hasTime) && gaps.some((g) => Math.abs(g - Math.round(g)) > 1e-9)) {
    const trend = linearFit(values);
    return { length: k, at: (x) => ({ kind: 'number', value: trend(x) }) };
  }
  const days = gaps.map(Math.trunc);
  const dayStep = days[0] ?? 0;
  if (days.every((d) => d === dayStep)) {
    const last = values[k - 1] ?? 0;
    return { length: k, at: (x) => ({ kind: 'number', value: last + dayStep * (x - k + 1) }) };
  }
  return copyRun(cells);
}

function numberRun(cells: SourceCell[], ctx: ProjectionContext, lone: boolean): Run {
  const values = cells.map((c) => c.numeric ?? 0);
  if (values.length === 1) {
    const v = values[0] ?? 0;
    // A lone number repeats unless Fill Series asks for steps; inside a mixed
    // source it steps by one per cycle, except right after a blank cell.
    const step = ctx.growth || (lone && !ctx.series) ? 0 : ctx.sign;
    return { length: 1, at: (x) => ({ kind: 'number', value: v + step * x }) };
  }
  const trend = ctx.growth ? growthFit(values) : linearFit(values);
  return { length: values.length, at: (x) => ({ kind: 'number', value: trend(x) }) };
}

function textRun(cells: SourceCell[], atoms: TextSeriesAtom[], ctx: ProjectionContext): Run {
  const shape = atoms[atoms.length - 1] as TextSeriesAtom;
  const casing = cells[0]?.text ?? '';
  // List positions are unwrapped so Sat, Sun steps forward by one.
  const positions: number[] = [];
  atoms.forEach((atom, i) => {
    const raw = atom.kind === 'list' ? atom.index : atom.n;
    const prev = positions[i - 1];
    if (prev === undefined || atom.kind !== 'list') {
      positions.push(raw);
      return;
    }
    const len = atom.list.length;
    let diff = (((raw - prev) % len) + len) % len;
    if (diff > len / 2) diff -= len;
    positions.push(prev + diff);
  });
  const start = positions[0] ?? 0;
  const gaps = positions.slice(1).map((p, i) => p - (positions[i] ?? 0));
  if (gaps.length > 1 && !allEqual(gaps)) return copyRun(cells);
  const trend = positions.length === 1 ? (x: number) => start + ctx.sign * x : linearFit(positions);
  return {
    length: atoms.length,
    at: (x) => ({
      kind: 'text',
      value: textSeriesValue(shape, Math.round(trend(x)), ctx.locale, casing),
    }),
  };
}

type SlotKind =
  | { type: 'number' }
  | { type: 'date' }
  | { type: 'text'; atom: TextSeriesAtom }
  | { type: 'single' };

const slotKind = (cell: SourceCell, ctx: ProjectionContext): SlotKind => {
  if (cell.formula !== null) return { type: 'single' };
  if (cell.numeric !== null) return cell.dateKind ? { type: 'date' } : { type: 'number' };
  if (cell.text !== null) {
    const atom = textSeriesAtom(cell.text, ctx.locale, ctx.userLists);
    if (atom) return { type: 'text', atom };
  }
  return { type: 'single' };
};

const sameRun = (a: SlotKind, b: SlotKind, cellA: SourceCell, cellB: SourceCell): boolean => {
  if (a.type === 'text' && b.type === 'text') return sameTextSeries(a.atom, b.atom);
  if (a.type === 'date' && b.type === 'date') return cellA.dateKind === cellB.dateKind;
  return a.type === 'number' && b.type === 'number';
};

/**
 * Inspect a 1D source line and produce a series projector. The line splits
 * into runs of consecutive cells of one kind (numbers, dates, one list or one
 * numbered text); each run extends as its own series each time the source
 * pattern repeats, and every other cell, formulas included, repeats as-is.
 */
export function buildProjection(line: SourceCell[], ctx: ProjectionContext): SeriesProjection {
  if (line.length === 0) return { at: () => null };
  if (ctx.dateUnit) {
    const projection = buildDateUnitProjection(line, ctx.dateUnit, ctx.sign, ctx.date1904);
    if (projection) return projection;
  }
  const filled = line.filter((cell) => !cell.blank);
  if (filled.length >= 2 && filled.length < line.length) {
    // Blank cells keep their place but do not take part in the series.
    const inner = buildProjection(filled, ctx);
    const ordinal = line.map((_, i) => line.slice(0, i).filter((cell) => !cell.blank).length);
    return {
      at: (i) => {
        const slot = (i - 1) % line.length;
        if (line[slot]?.blank) return { kind: 'blank' };
        const cycle = Math.floor((i - 1) / line.length);
        return inner.at(cycle * filled.length + (ordinal[slot] ?? 0) + 1);
      },
    };
  }
  const kinds = line.map((cell) => slotKind(cell, ctx));
  kinds.forEach((kind, i) => {
    const prev = kinds[i - 1];
    if (kind.type !== 'text' || prev?.type !== 'text') return;
    const joined = retargetTextSeries(kind.atom, prev.atom, ctx.locale);
    if (joined) kinds[i] = { type: 'text', atom: joined };
  });
  const slots: { run: Run; offset: number }[] = [];
  let start = 0;
  while (start < line.length) {
    const kind = kinds[start] as SlotKind;
    let end = start + 1;
    while (
      end < line.length &&
      kind.type !== 'single' &&
      sameRun(kind, kinds[end] as SlotKind, line[start] as SourceCell, line[end] as SourceCell)
    ) {
      end += 1;
    }
    const cells = line.slice(start, end);
    const run =
      kind.type === 'number'
        ? numberRun(cells, ctx, line.length === 1 || line[start - 1]?.blank === true)
        : kind.type === 'date'
          ? dateRun(cells, ctx)
          : kind.type === 'text'
            ? textRun(
                cells,
                kinds.slice(start, end).map((k) => (k as { atom: TextSeriesAtom }).atom),
                ctx,
              )
            : copyRun(cells);
    for (let offset = 0; offset < cells.length; offset += 1) slots.push({ run, offset });
    start = end;
  }
  return {
    at: (i) => {
      const cycle = Math.floor((i - 1) / line.length) + 1;
      const slot = slots[(i - 1) % line.length];
      return slot ? slot.run.at(slot.run.length * cycle + slot.offset) : null;
    },
  };
}

export const projectedCell = (cell: SourceCell | undefined): ProjectedCell => {
  if (!cell || cell.blank) return { kind: 'blank' };
  if (cell.formula !== null) return { kind: 'formula', formula: cell.formula, source: cell };
  if (cell.numeric !== null) return { kind: 'number', value: cell.numeric };
  if (cell.text !== null) return { kind: 'text', value: cell.text };
  if (cell.bool !== null) return { kind: 'bool', value: cell.bool };
  if (cell.errorCode !== null) return { kind: 'error', code: cell.errorCode };
  return { kind: 'blank' };
};
