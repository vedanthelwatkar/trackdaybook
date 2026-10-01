import { dayKey, normaliseDateCell, sheetName, timeOfDay } from '../lib/dates'
import { roundMoney } from '../lib/money'
import { containsId, invalidJsonError, isRecord, notANumberError, readJsonArray, readNumber } from './cells'
import { findRow, nextRowNumber, withRow, type Row, type RowPatch, type SheetData } from './sheets'
import { readBook, serialized, transact, type Book } from './workbook'

export const CATEGORIES = [
  'Food',
  'Vehicle',
  'Savings',
  'Quick Commerce',
  'Shopping',
  'Travelling',
  'Utilities',
  'Other',
] as const
export type Category = (typeof CATEGORIES)[number]

export const PAYMENT_METHODS = ['Mastercard Credit Card', 'RuPay Credit Card', 'UPI', 'Cash'] as const
export type PaymentMethod = (typeof PAYMENT_METHODS)[number]

export const UPI_APPS = ['BHIM', 'GPay', 'MobiKwik', 'Amazon Pay', 'Navi', 'Paytm', 'WhatsApp', 'Others'] as const
export type UpiApp = (typeof UPI_APPS)[number]

export const EXPENSE_HEADERS = ['Date', ...CATEGORIES, 'Total', 'Details']
const TOTAL_COL = CATEGORIES.length + 1
export const DETAILS_COL = CATEGORIES.length + 2

export interface ExpenseEntry {
  /** Client-generated; makes retries after a network failure idempotent. */
  id?: string
  item: string
  amount: number
  category: string
  /** Missing on entries saved before payment methods existed. */
  payment?: string
  /** Only set when `payment` is UPI. */
  upiApp?: string
  /** Added automatically by a daily autopay (see autopay.ts), not typed in. */
  auto?: boolean
  time: string
}

export interface ExpenseSnapshot {
  /** "dd/mm/yyyy" this snapshot describes. */
  day: string
  todayTotal: number
  monthTotal: number
  entries: ExpenseEntry[]
  /** Today's Details cell isn't valid JSON, so entries can't be shown or added until it's fixed in Excel. */
  detailsInvalid: boolean
}

export interface NewExpense {
  id: string
  amount: number
  category: Category
  item: string
  payment: PaymentMethod
  upiApp?: UpiApp
  /** When it was spent; defaults to now. May be an earlier day, even in another month. */
  at?: Date
}

/** "UPI · GPay", "Cash", or '' for entries saved before payment methods existed. */
export function paymentLabel(e: Pick<ExpenseEntry, 'payment' | 'upiApp'>): string {
  if (!e.payment) return ''
  return e.payment === 'UPI' && e.upiApp ? `UPI · ${e.upiApp}` : e.payment
}

/** Turns whatever is in the Details JSON into displayable entries, skipping anything unrecognisable. */
function toEntries(items: unknown[]): ExpenseEntry[] {
  return items
    .filter(isRecord)
    .filter((x) => x.removed !== true) // a deleted autopay's marker
    .map((x) => ({
    id: typeof x.id === 'string' ? x.id : undefined,
    item: typeof x.item === 'string' ? x.item : '',
    amount: typeof x.amount === 'number' ? x.amount : (readNumber(x.amount as string) ?? 0),
    category: typeof x.category === 'string' ? x.category : '',
    payment: typeof x.payment === 'string' ? x.payment : undefined,
    upiApp: typeof x.upiApp === 'string' ? x.upiApp : undefined,
    auto: x.auto === true ? true : undefined,
    time: typeof x.time === 'string' ? x.time : '',
  }))
}

/**
 * Computes the cells to write for adding `entry` to the day's row, based on the row as it is
 * in Excel right now. Returns a patch where `null` means "leave this cell untouched".
 * Refuses (throws) rather than overwrite cells it can't interpret.
 */
export function mergeExpense(existing: Row | null, day: string, entry: ExpenseEntry & { category: Category }): RowPatch {
  const patch: RowPatch = Array(EXPENSE_HEADERS.length).fill(null)
  const categoryValues = CATEGORIES.map((c, i) => {
    const n = readNumber(existing?.[1 + i])
    if (n === null) throw notANumberError(c)
    return n
  })
  const details = readJsonArray(existing?.[DETAILS_COL])
  if (!details.ok) throw invalidJsonError('Details')

  const col = CATEGORIES.indexOf(entry.category)
  categoryValues[col] = roundMoney(categoryValues[col]! + entry.amount)

  if (!existing) {
    patch[0] = day // written as a text cell, so Excel never turns it into a date serial
    categoryValues.forEach((v, i) => (patch[1 + i] = v))
  } else {
    patch[1 + col] = categoryValues[col]!
  }
  patch[TOTAL_COL] = roundMoney(categoryValues.reduce((a, b) => a + b, 0))
  patch[DETAILS_COL] = JSON.stringify([...details.items, entry])
  return patch
}

function snapshot(data: SheetData | null, day: string): ExpenseSnapshot {
  let monthTotal = 0
  let today: Row | null = null
  for (const row of data?.rows ?? []) {
    const date = normaliseDateCell(row[0])
    if (!date) continue // header or stray rows
    monthTotal += readNumber(row[TOTAL_COL]) ?? 0
    if (date === day) today = row
  }
  const details = readJsonArray(today?.[DETAILS_COL])
  return {
    day,
    todayTotal: today ? (readNumber(today[TOTAL_COL]) ?? 0) : 0,
    monthTotal: roundMoney(monthTotal),
    entries: details.ok ? toEntries(details.items) : [],
    detailsInvalid: !details.ok,
  }
}

export async function loadExpenses(now = new Date()): Promise<ExpenseSnapshot> {
  return snapshot((await readBook()).read(sheetName('Expenses', now)), dayKey(now))
}

export function addExpense(input: NewExpense, now = new Date()): Promise<ExpenseSnapshot> {
  const name = sheetName('Expenses', now)
  const day = dayKey(now)
  const at = input.at ?? now
  const entry: ExpenseEntry & { id: string; category: Category } = {
    id: input.id,
    item: input.item.trim(),
    amount: input.amount,
    category: input.category,
    payment: input.payment,
    ...(input.payment === 'UPI' && input.upiApp ? { upiApp: input.upiApp } : {}),
    time: timeOfDay(at),
  }

  // The change is always computed from the workbook as downloaded right now (never from UI state),
  // and re-computed from the newer version if the upload's If-Match check fails.
  return serialized(() =>
    transact((book) => {
      const written = writeEntry(book, at, entry)
      // The screen always shows today, whichever day the entry went to.
      const today = written && dayKey(at) === day ? written : book.read(name)
      return { result: snapshot(today, day), changed: written !== null }
    }),
  )
}

/**
 * Adds `entry` to the row for `date` in that month's sheet (creating either if needed).
 * Returns the updated sheet, or null when an entry with the same id is already there.
 */
export function writeEntry(book: Book, date: Date, entry: ExpenseEntry & { id: string; category: Category }): SheetData | null {
  const name = sheetName('Expenses', date)
  const day = dayKey(date)
  const data = book.ensureSheet(name, EXPENSE_HEADERS)
  const found = findRow(data, (c) => normaliseDateCell(c) === day)

  const existingDetails = readJsonArray(found?.row[DETAILS_COL])
  if (existingDetails.ok && containsId(existingDetails.items, entry.id)) return null // already saved by an earlier attempt

  const patch = mergeExpense(found?.row ?? null, day, entry)
  const rowNumber = found?.rowNumber ?? nextRowNumber(data)
  const written = book.writeRow(name, rowNumber, patch, found?.row)
  return withRow(data, rowNumber, written)
}

/**
 * Removes one of the day's entries by id: takes its amount off its category and the Total,
 * and drops it from Details. A deleted autopay leaves `{ id, removed: true }` behind so the
 * daily catch-up doesn't add it again. Deleting something already gone changes nothing.
 */
export function removeExpense(existing: Row, id: string): RowPatch | 'delete-row' | null {
  const details = readJsonArray(existing[DETAILS_COL])
  if (!details.ok) throw invalidJsonError('Details')
  const index = details.items.findIndex((x) => isRecord(x) && x.id === id && x.removed !== true)
  if (index === -1) return null
  const entry = details.items[index] as Record<string, unknown>

  const categoryValues = CATEGORIES.map((c, i) => {
    const n = readNumber(existing[1 + i])
    if (n === null) throw notANumberError(c)
    return n
  })
  const patch: RowPatch = Array(EXPENSE_HEADERS.length).fill(null)
  const col = CATEGORIES.indexOf(entry.category as Category)
  const amount = typeof entry.amount === 'number' ? entry.amount : (readNumber(entry.amount as string) ?? 0)
  if (col !== -1) {
    categoryValues[col] = Math.max(0, roundMoney(categoryValues[col]! - amount))
    patch[1 + col] = categoryValues[col]!
  }
  patch[TOTAL_COL] = roundMoney(categoryValues.reduce((a, b) => a + b, 0))
  const rest = [...details.items]
  if (entry.auto === true) rest[index] = { id, removed: true }
  else rest.splice(index, 1)
  // Nothing left that day (and no amounts typed straight into Excel): drop the whole row.
  if (rest.length === 0 && categoryValues.every((v) => v === 0)) return 'delete-row'
  patch[DETAILS_COL] = JSON.stringify(rest)
  return patch
}

export function deleteExpense(id: string, now = new Date()): Promise<ExpenseSnapshot> {
  const name = sheetName('Expenses', now)
  const day = dayKey(now)
  return serialized(() =>
    transact((book) => {
      const data = book.read(name)
      const found = data && findRow(data, (c) => normaliseDateCell(c) === day)
      const patch = found ? removeExpense(found.row, id) : null
      if (!data || !found || !patch) return { result: snapshot(data, day), changed: false }
      if (patch === 'delete-row') {
        book.deleteRow(name, found.rowNumber)
        return { result: snapshot(book.read(name), day), changed: true }
      }
      const written = book.writeRow(name, found.rowNumber, patch, found.row)
      return { result: snapshot(withRow(data, found.rowNumber, written), day), changed: true }
    }),
  )
}
