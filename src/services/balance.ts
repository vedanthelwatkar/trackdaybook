/**
 * Starting balance for each month, kept in a "Balance" sheet: one row per month. On the last day
 * of a month, once the salary is in, you record what the next month starts with: your bank
 * balance plus the salary, as typed. Nothing is worked out from logged spending.
 *
 * It never touches the Expenses sheets.
 */
import { dayKey, monthLabel, normaliseDateCell } from '../lib/dates'
import { roundMoney } from '../lib/money'
import { readNumber } from './cells'
import { findRow, nextRowNumber, type Row } from './sheets'
import { readBook, serialized, transact, type Book } from './workbook'

export const BALANCE_SHEET = 'Balance'
export const BALANCE_HEADERS = ['Month', 'Salary', 'Carried over', 'Starting balance', 'Recorded on']

export interface MonthBalance {
  /** "Dec 2026", like the month sheet names. */
  month: string
  salary: number
  /** What was left in the bank before the salary came in. */
  carried: number
  /** salary + carried: what the month starts with. */
  start: number
  /** "dd/mm/yyyy": when it was recorded. */
  recordedOn: string
}

export interface NewBalance {
  /** Any day in the month this balance starts. */
  month: Date
  salary: number
  carried: number
}

const MONTH_RE = /^([A-Z][a-z]{2}) (\d{4})$/

/** First day of the month after `d`. */
export const nextMonth = (d: Date) => new Date(d.getFullYear(), d.getMonth() + 1, 1)

/** Whether `d` is the last day of its month (30th, 31st, or 28th/29th in February). */
export const isLastDayOfMonth = (d: Date) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1).getMonth() !== d.getMonth()

/**
 * Which month a balance recorded on `today` is for: the next one on the last day of the month
 * (the salary has just come in for it), otherwise the month you're in (recorded a little late).
 */
export const balanceMonthFor = (today: Date) => (isLastDayOfMonth(today) ? nextMonth(today) : new Date(today.getFullYear(), today.getMonth(), 1))

function parseRow(row: Row): MonthBalance | null {
  const [monthCell, salaryCell, carriedCell, , recordedCell] = row
  if (typeof monthCell !== 'string' || !MONTH_RE.test(monthCell.trim())) return null
  const salary = readNumber(salaryCell)
  const carried = readNumber(carriedCell)
  if (salary === null || carried === null) return null
  const start = roundMoney(salary + carried)
  if (start <= 0) return null
  return { month: monthCell.trim(), salary: roundMoney(salary), carried: roundMoney(carried), start, recordedOn: normaliseDateCell(recordedCell) ?? '' }
}

export function readBalances(book: Book): MonthBalance[] {
  return (book.read(BALANCE_SHEET)?.rows ?? []).map(parseRow).filter((b): b is MonthBalance => b !== null)
}

/** The balance recorded for the month `d` is in, if any. */
export const balanceIn = (list: MonthBalance[], d: Date) => list.find((b) => b.month === monthLabel(d)) ?? null

export async function loadBalances(): Promise<MonthBalance[]> {
  return readBalances(await readBook())
}

const findMonth = (book: Book, month: string) => {
  const data = book.read(BALANCE_SHEET)
  return data ? findRow(data, (c) => typeof c === 'string' && c.trim() === month) : null
}

/** Records (or replaces) a month's starting balance and returns the updated list. */
export function setBalance(input: NewBalance, now = new Date()): Promise<MonthBalance[]> {
  const month = monthLabel(input.month)
  const salary = roundMoney(input.salary)
  const carried = roundMoney(input.carried)
  return serialized(() =>
    transact((book) => {
      const existing = balanceIn(readBalances(book), input.month)
      if (existing && existing.salary === salary && existing.carried === carried) return { result: readBalances(book), changed: false }
      const data = book.ensureSheet(BALANCE_SHEET, BALANCE_HEADERS)
      const found = findMonth(book, month)
      // Month and dates are text, like the other sheets, so Excel never turns them into serials.
      book.writeRow(BALANCE_SHEET, found?.rowNumber ?? nextRowNumber(data), [month, salary, carried, roundMoney(salary + carried), dayKey(now)])
      return { result: readBalances(book), changed: true }
    }),
  )
}

export function removeBalance(monthDate: Date): Promise<MonthBalance[]> {
  return serialized(() =>
    transact((book) => {
      const found = findMonth(book, monthLabel(monthDate))
      if (!found) return { result: readBalances(book), changed: false }
      book.deleteRow(BALANCE_SHEET, found.rowNumber)
      return { result: readBalances(book), changed: true }
    }),
  )
}
