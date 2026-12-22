/**
 * The monthly budget, kept in a "Budget" sheet in the workbook so it can be read and edited in
 * Excel too (and by anything else that reads the workbook). One row per change: a budget holds
 * from its month until the next row, so changing it never rewrites how past months went.
 *
 * It's for day-to-day spending: Savings and Subscriptions are left out of what's used.
 */
import { dayKey, fromDayKey, normaliseDateCell, sheetName } from '../lib/dates'
import { roundMoney } from '../lib/money'
import { readNumber } from './cells'
import { expenseLayout, rowCategory, rowTotal, type Category } from './expenses'
import { findRow, nextRowNumber, type Row } from './sheets'
import { readBook, serialized, transact, type Book } from './workbook'

export const BUDGET_SHEET = 'Budget'
export const BUDGET_HEADERS = ['From', 'Monthly budget']
/** Fixed or put aside, so not part of what the budget is for. */
export const NOT_BUDGETED: Category[] = ['Savings', 'Subscriptions']

export interface BudgetStatus {
  /** null when no budget is set for the month. */
  budget: number | null
  /** Spent this month, without Savings and Subscriptions. */
  used: number
  /** budget minus used; negative when over. null without a budget. */
  left: number | null
}

const firstOfMonth = (d: Date) => new Date(d.getFullYear(), d.getMonth(), 1)

/** One sheet row, or null for the header, blank rows and anything that doesn't make sense. */
function parseRow(row: Row): { from: Date; amount: number } | null {
  const day = normaliseDateCell(row[0])
  const amount = readNumber(row[1])
  return day && amount !== null && amount >= 0 ? { from: firstOfMonth(fromDayKey(day)), amount } : null
}

/** The budget that applies to `month`: the latest one starting in or before it. 0 means none. */
export function budgetFor(book: Book, month: Date): number | null {
  const start = firstOfMonth(month).getTime()
  let latest: { from: Date; amount: number } | null = null
  for (const row of book.read(BUDGET_SHEET)?.rows ?? []) {
    const b = parseRow(row)
    // Of two rows for one month, the lower (later) one wins.
    if (b && b.from.getTime() <= start && (!latest || b.from >= latest.from)) latest = b
  }
  return latest && latest.amount > 0 ? latest.amount : null
}

export function budgetStatus(book: Book, month: Date): BudgetStatus {
  const data = book.read(sheetName('Expenses', month))
  const layout = expenseLayout(data)
  let used = 0
  for (const row of data?.rows ?? []) {
    if (!normaliseDateCell(row[0])) continue // header or stray rows
    used += rowTotal(row, layout) - NOT_BUDGETED.reduce((a, c) => a + rowCategory(row, layout, c), 0)
  }
  used = roundMoney(Math.max(0, used))
  const budget = budgetFor(book, month)
  return { budget, used, left: budget === null ? null : roundMoney(budget - used) }
}

export async function loadBudget(month = new Date()): Promise<BudgetStatus> {
  return budgetStatus(await readBook(), month)
}

/** Sets the budget from `month` on; null stops it from that month. Returns the month's status. */
export function setBudget(amount: number | null, month = new Date()): Promise<BudgetStatus> {
  return serialized(() =>
    transact((book) => {
      if (budgetFor(book, month) === amount) return { result: budgetStatus(book, month), changed: false }
      const data = book.ensureSheet(BUDGET_SHEET, BUDGET_HEADERS)
      const start = firstOfMonth(month)
      const found = findRow(data, (c) => {
        const day = normaliseDateCell(c)
        return day !== null && firstOfMonth(fromDayKey(day)).getTime() === start.getTime()
      })
      // The date is text, like the other sheets' Date columns, so Excel never turns it into a serial.
      book.writeRow(BUDGET_SHEET, found?.rowNumber ?? nextRowNumber(data), [dayKey(start), amount ?? 0], found?.row)
      return { result: budgetStatus(book, month), changed: true }
    }),
  )
}
