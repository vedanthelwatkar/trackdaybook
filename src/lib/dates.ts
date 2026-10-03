const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']

const pad = (n: number) => String(n).padStart(2, '0')

/** "30/09/2026": the value stored in the Date column. Always local time. */
export function dayKey(now: Date): string {
  return `${pad(now.getDate())}/${pad(now.getMonth() + 1)}/${now.getFullYear()}`
}

/** "14:20" in local 24-hour time. */
export function timeOfDay(now: Date): string {
  return `${pad(now.getHours())}:${pad(now.getMinutes())}`
}

/** "Sep 2026": month prefix for sheet names. Fixed English so it never depends on locale. */
export function monthLabel(now: Date): string {
  return `${MONTHS[now.getMonth()]} ${now.getFullYear()}`
}

export type SheetKind = 'Expenses' | 'Study'

/**
 * Where a sheet goes in the workbook: month sheets newest first, Expenses before Study within a
 * month. Bigger sorts first; null for sheets that aren't Daybook month sheets.
 */
export function monthSheetRank(name: string): number | null {
  const m = /^([A-Z][a-z]{2}) (\d{4}) - (Expenses|Study)$/.exec(name)
  const month = m ? MONTHS.indexOf(m[1]!) : -1
  if (!m || month === -1) return null
  return (Number(m[2]) * 12 + month) * 2 + (m[3] === 'Expenses' ? 1 : 0)
}

export function sheetName(kind: SheetKind, now: Date): string {
  return `${monthLabel(now)} - ${kind}`
}

/**
 * Normalises a Date cell back to "dd/mm/yyyy". The app writes text, but if the
 * cell was edited in Excel it may come back as a date serial number.
 */
export function normaliseDateCell(value: unknown): string | null {
  if (typeof value === 'number' && Number.isFinite(value) && value > 0) {
    // Excel serial: days since 1899-12-30.
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(value) * 86_400_000)
    return `${pad(d.getUTCDate())}/${pad(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`
  }
  if (typeof value !== 'string') return null
  const m = /^'?\s*(\d{1,2})\/(\d{1,2})\/(\d{4})\s*$/.exec(value)
  if (!m) return null
  return `${pad(Number(m[1]))}/${pad(Number(m[2]))}/${m[3]}`
}

/** "Tuesday, 29 September" for the header. */
export function longDate(now: Date): string {
  return now.toLocaleDateString('en-IN', { weekday: 'long', day: 'numeric', month: 'long' })
}

/** "2026-09-30T14:20": the value format of `<input type="datetime-local">`, in local time. */
export function toLocalInput(d: Date): string {
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`
}

/** Parses a datetime-local value as local time; null for '' or anything malformed. */
export function fromLocalInput(value: string): Date | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/.exec(value)
  if (!m) return null
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4]), Number(m[5]))
  return Number.isNaN(d.getTime()) ? null : d
}

/** Midnight (local) of a "dd/mm/yyyy" day key. */
export function fromDayKey(day: string): Date {
  return new Date(Number(day.slice(6)), Number(day.slice(3, 5)) - 1, Number(day.slice(0, 2)))
}

/** "Today" or "Yesterday" relative to `now`; null for any other day. */
export function dayWord(at: Date, now: Date): 'Today' | 'Yesterday' | null {
  const days = Math.round(
    (new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime() -
      new Date(at.getFullYear(), at.getMonth(), at.getDate()).getTime()) /
      86_400_000,
  )
  return days === 0 ? 'Today' : days === 1 ? 'Yesterday' : null
}

/** "28 Sep", or "28 Sep '25" in an earlier year. */
export function shortDate(at: Date, now: Date): string {
  return `${at.getDate()} ${MONTHS[at.getMonth()]}${at.getFullYear() === now.getFullYear() ? '' : ` '${String(at.getFullYear()).slice(-2)}`}`
}

/** "Today · 14:20", "Yesterday · 21:05", "28 Sep · 09:15", or "28 Sep '25 · 09:15" in an earlier year. */
export function whenLabel(at: Date, now: Date): string {
  return `${dayWord(at, now) ?? shortDate(at, now)} · ${timeOfDay(at)}`
}

/** What a form's date/time value means right now: the picked time, or now when it's '' (or unreadable). */
export function resolveWhen(value: string, now: Date): { at: Date; picked: Date | null; future: boolean } {
  const picked = fromLocalInput(value)
  // Compared at minute precision, like the picker itself.
  return { at: picked ?? now, picked, future: picked !== null && toLocalInput(picked) > toLocalInput(now) }
}

/** Newest first by time of day; entries without a time keep their order at the end. */
export function newestFirst<T extends { time: string }>(items: T[]): T[] {
  return [...items].reverse().sort((a, b) => (b.time || '').localeCompare(a.time || ''))
}
