const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']

const pad = (n: number) => String(n).padStart(2, '0')

/** "30/09/2026" — the value stored in the Date column. Always local time. */
export function dayKey(now: Date): string {
  return `${pad(now.getDate())}/${pad(now.getMonth() + 1)}/${now.getFullYear()}`
}

/** "14:20" in local 24-hour time. */
export function timeOfDay(now: Date): string {
  return `${pad(now.getHours())}:${pad(now.getMinutes())}`
}

/** "Sep 2026" — month prefix for sheet names. Fixed English so it never depends on locale. */
export function monthLabel(now: Date): string {
  return `${MONTHS[now.getMonth()]} ${now.getFullYear()}`
}

export type SheetKind = 'Expenses' | 'Study'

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
