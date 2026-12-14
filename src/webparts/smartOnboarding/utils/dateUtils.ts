/**
 * Date-only helpers.  Hire start dates and due dates are plain calendar dates, so they are
 * carried as 'YYYY-MM-DD' strings and never pass through the viewer's time zone.
 */

const HALF_DAY_MS = 12 * 60 * 60 * 1000;

function pad(n: number): string {
  return n < 10 ? '0' + n : String(n);
}

/** Converts a date-only value returned by SharePoint REST into 'YYYY-MM-DD'. */
export function fromSharePointDate(value: string | null | undefined): string {
  if (!value) return '';
  const t = Date.parse(value);
  if (isNaN(t)) return '';
  // SharePoint returns a date-only value as local midnight expressed in UTC, which can fall on
  // the neighboring UTC date.  Moving to midday makes the UTC date match the calendar date.
  return new Date(t + HALF_DAY_MS).toISOString().slice(0, 10);
}

/** Converts 'YYYY-MM-DD' into a value SharePoint stores as the same calendar date. */
export function toSharePointDate(value: string): string | null {
  return /^\d{4}-\d{2}-\d{2}$/.test(value) ? value + 'T12:00:00Z' : null;
}

export function parseDateOnly(value: string): Date | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value || '');
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}

export function addDays(value: string, days: number): string {
  const d = parseDateOnly(value);
  if (!d) return '';
  d.setDate(d.getDate() + days);
  return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
}

/** Moves by weekdays, skipping Saturdays and Sundays.  Zero stays on the same date. */
export function addBusinessDays(value: string, days: number): string {
  const d = parseDateOnly(value);
  if (!d) return '';
  const step = days < 0 ? -1 : 1;
  let left = Math.abs(days);
  while (left > 0) {
    d.setDate(d.getDate() + step);
    const wd = d.getDay();
    if (wd !== 0 && wd !== 6) left--;
  }
  return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
}

export function todayDateOnly(): string {
  const d = new Date();
  return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
}

/** Whole days from today to the date; negative when the date has passed. */
export function daysFromToday(value: string): number | null {
  const d = parseDateOnly(value);
  const t = parseDateOnly(todayDateOnly());
  if (!d || !t) return null;
  return Math.round((d.getTime() - t.getTime()) / 86400000);
}

export function formatDate(value: string): string {
  const d = parseDateOnly(value);
  if (!d) return '';
  return d.toLocaleDateString(undefined, { month: 'short', day: 'numeric', year: 'numeric' });
}

export function formatDateTime(value: string): string {
  const t = Date.parse(value);
  if (isNaN(t)) return '';
  return new Date(t).toLocaleString(undefined, { month: 'short', day: 'numeric', year: 'numeric', hour: 'numeric', minute: '2-digit' });
}

/** Human wording for a due date: "Overdue by 2 days", "Due today", "Due in 3 days". */
export function describeDue(value: string): string {
  const n = daysFromToday(value);
  if (n === null) return '';
  if (n < 0) return 'Overdue by ' + -n + (n === -1 ? ' day' : ' days');
  if (n === 0) return 'Due today';
  if (n === 1) return 'Due tomorrow';
  return 'Due in ' + n + ' days';
}
