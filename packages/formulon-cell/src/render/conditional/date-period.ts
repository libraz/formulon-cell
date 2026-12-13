import type { CellValue } from '../../engine/types.js';
import type { WorkbookHandle } from '../../engine/workbook-handle.js';
import { excelSerialToDate } from '../../format/date-serial.js';
import type { ConditionalRule } from '../../store/store.js';

const DAY_MS = 86_400_000;

function normalizeDate(d: Date): number {
  return Math.floor(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()) / DAY_MS);
}

export function cellDateDay(v: CellValue, date1904: boolean): number | null {
  if (v.kind === 'number' && Number.isFinite(v.value)) {
    const date = excelSerialToDate(v.value, date1904);
    return date === null ? null : normalizeDate(date);
  }
  if (v.kind === 'text') {
    const time = Date.parse(v.value);
    if (Number.isFinite(time)) return normalizeDate(new Date(time));
  }
  return null;
}

function weekStart(day: number): number {
  const d = new Date(day * DAY_MS);
  const dow = (d.getUTCDay() + 6) % 7;
  return day - dow;
}

function monthKey(day: number): number {
  const d = new Date(day * DAY_MS);
  return d.getUTCFullYear() * 12 + d.getUTCMonth();
}

/** The day number (days since the Unix epoch) time-period rules judge by: the workbook's day of
 *  its last recalculation, else the local date. */
export function recalcDayNumber(wb: WorkbookHandle | null, date1904: boolean): number {
  const serial = wb ? wb.recalcTodaySerial() : Number.NaN;
  const date = Number.isFinite(serial) ? excelSerialToDate(serial, date1904) : null;
  if (date) return normalizeDate(date);
  const now = new Date();
  return Math.floor(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) / DAY_MS);
}

export function datePeriodMatches(
  day: number,
  period: Extract<ConditionalRule, { kind: 'date-occurring' }>['period'],
  today: number,
): boolean {
  switch (period) {
    case 'yesterday':
      return day === today - 1;
    case 'today':
      return day === today;
    case 'tomorrow':
      return day === today + 1;
    case 'last7':
      return day >= today - 6 && day <= today;
    case 'last-week':
      return weekStart(day) === weekStart(today) - 7;
    case 'this-week':
      return weekStart(day) === weekStart(today);
    case 'next-week':
      return weekStart(day) === weekStart(today) + 7;
    case 'last-month':
      return monthKey(day) === monthKey(today) - 1;
    case 'this-month':
      return monthKey(day) === monthKey(today);
    case 'next-month':
      return monthKey(day) === monthKey(today) + 1;
    default:
      return false;
  }
}
