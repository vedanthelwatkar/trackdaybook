import { dayKey, fromDayKey, normaliseDateCell, sheetName, timeOfDay } from '../lib/dates'
import { roundMoney } from '../lib/money'
import { containsId, invalidJsonError, isRecord, notANumberError, readJsonArray, readNumber } from './cells'
import { GraphError } from './graphClient'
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
  'Subscriptions',
  'Health',
  'Casual',
  'Other',
] as const
export type Category = (typeof CATEGORIES)[number]

export const PAYMENT_METHODS = ['Credit Card', 'Debit Card', 'UPI', 'Cash'] as const
export type PaymentMethod = (typeof PAYMENT_METHODS)[number]

export const UPI_APPS = ['BHIM', 'GPay', 'MobiKwik', 'Amazon Pay', 'Navi', 'Paytm', 'WhatsApp', 'Others'] as const
export type UpiApp = (typeof UPI_APPS)[number]

export const EXPENSE_HEADERS = ['Date', ...CATEGORIES, 'Total', 'Details']

/**
 * Where each column of an Expenses sheet is, read from its header row by name. Sheets written
 * before a category existed simply lack its column (read as 0), so old and new layouts both work.
 */
export interface ExpenseLayout {
  /** Excel row number of the header row; null when the sheet has none (then the default layout applies). */
  headerRow: number | null
  /** Column index of each category, in CATEGORIES order; null when the sheet has no such column. */
  cat: (number | null)[]
  total: number
  details: number
  width: number
}

function layoutFromHeader(header: Row, headerRow: number | null): ExpenseLayout | null {
  const find = (name: string) => {
    const i = header.findIndex((c) => typeof c === 'string' && c.trim().toLowerCase() === name.toLowerCase())
    return i === -1 ? null : i
  }
  const total = find('Total')
  const details = find('Details')
  if (total === null || details === null) return null
  const cat = CATEGORIES.map(find)
  const width = Math.max(total, details, ...cat.map((c) => c ?? 0)) + 1
  return { headerRow, cat, total, details, width }
}

const DEFAULT_LAYOUT = layoutFromHeader(EXPENSE_HEADERS, null)!

export function expenseLayout(data: SheetData | null): ExpenseLayout {
  for (let i = 0; i < (data?.rows.length ?? 0); i++) {
    const row = data!.rows[i]!
    if (typeof row[0] === 'string' && row[0].trim().toLowerCase() === 'date') {
      const layout = layoutFromHeader(row, data!.startRow + i)
      if (layout) return layout
    }
  }
  return DEFAULT_LAYOUT
}

/** A day row's amount per category (CATEGORIES order); refuses text where a number belongs. */
function categoryValues(row: Row | null | undefined, layout: ExpenseLayout): number[] {
  return CATEGORIES.map((c, i) => {
    const col = layout.cat[i]
    if (col === null || col === undefined) return 0
    const n = readNumber(row?.[col])
    if (n === null) throw notANumberError(c)
    return n
  })
}

/** A day row's Total and Details cells, wherever its sheet keeps them. */
export const rowTotal = (row: Row, layout: ExpenseLayout) => readNumber(row[layout.total]) ?? 0
export const rowDetails = (row: Row | null | undefined, layout: ExpenseLayout) => readJsonArray(row?.[layout.details])
/** A category's amount in a day row (0 when the sheet has no column for it). */
export function rowCategory(row: Row, layout: ExpenseLayout, category: Category): number {
  const col = layout.cat[CATEGORIES.indexOf(category)]
  return col === null || col === undefined ? 0 : (readNumber(row[col]) ?? 0)
}

/**
 * The month's Expenses sheet, created if needed, with a column for every category. A column a
 * sheet is missing (one written before that category existed) is inserted where it belongs,
 * before the next category or Total, moving the cells to its right along; on a sheet with
 * formulas or merged cells, which that could break, it's added after the last column instead.
 */
export function ensureExpenseSheet(book: Book, name: string): { data: SheetData; layout: ExpenseLayout } {
  let data = book.ensureSheet(name, EXPENSE_HEADERS)
  let layout = expenseLayout(data)
  const headerRow = layout.headerRow
  if (headerRow === null) return { data, layout }
  for (let i = 0; i < CATEGORIES.length; i++) {
    if (layout.cat[i] !== null) continue
    const before = layout.cat.slice(i + 1).find((c) => c !== null) ?? layout.total
    const at = book.insertColumn(name, before) ? before : layout.width
    const header: RowPatch = Array(at + 1).fill(null)
    header[at] = CATEGORIES[i]!
    book.writeRow(name, headerRow, header)
    // Existing days get 0 in the new column, like every other category cell.
    for (const [r, row] of book.read(name)!.rows.entries()) {
      if (!normaliseDateCell(row[0])) continue
      const zero: RowPatch = Array(at + 1).fill(null)
      zero[at] = 0
      book.writeRow(name, data.startRow + r, zero, row)
    }
    data = book.read(name)!
    layout = expenseLayout(data)
  }
  return { data, layout }
}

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
  /** Split with others: what you paid in all. `amount` is that minus what's been paid back. */
  fullAmount?: number
  /** The others' shares (your own is fullAmount minus these), and who has paid you back. */
  split?: SplitShare[]
}

export interface SplitShare {
  name: string
  share: number
  repaid: boolean
  /** "dd/mm/yyyy" they paid you back; set while `repaid`. */
  repaidOn?: string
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
  /** Paid for others too: their names (and, when editing, who has already paid back). Split equally
   * unless every one of them has a `share`; yours is then whatever is left of the amount. */
  split?: { name: string; repaid?: boolean; repaidOn?: string; share?: number }[]
}

/** "UPI · GPay", "Cash", or '' for entries saved before payment methods existed. */
export function paymentLabel(e: Pick<ExpenseEntry, 'payment' | 'upiApp'>): string {
  if (!e.payment) return ''
  return e.payment === 'UPI' && e.upiApp ? `UPI · ${e.upiApp}` : e.payment
}

/** Equal shares of `full` between you and `people` others: each of theirs, rounded down to the paisa (you cover the rest). */
export function equalShare(full: number, people: number): number {
  return Math.floor((full * 100) / (people + 1)) / 100
}

/** Names cleaned up: trimmed, no blanks, no repeats (ignoring case). */
export function cleanNames<T extends { name: string }>(people: T[]): T[] {
  const seen = new Set<string>()
  return people
    .map((p) => ({ ...p, name: p.name.trim().replace(/\s+/g, ' ') }))
    .filter((p) => p.name !== '' && !seen.has(p.name.toLowerCase()) && seen.add(p.name.toLowerCase()))
}

function parseSplit(value: unknown): SplitShare[] | undefined {
  if (!Array.isArray(value)) return undefined
  const shares = value
    .filter(isRecord)
    .filter((x) => typeof x.name === 'string')
    .map((x) => ({
      name: x.name as string,
      share: typeof x.share === 'number' ? x.share : (readNumber(x.share as string) ?? 0),
      repaid: x.repaid === true,
      ...(x.repaid === true && typeof x.repaidOn === 'string' && normaliseDateCell(x.repaidOn) ? { repaidOn: normaliseDateCell(x.repaidOn)! } : {}),
    }))
  return shares.length > 0 ? shares : undefined
}

/** What's still to come back from the others. */
export const stillOwed = (split: SplitShare[] | undefined) => roundMoney((split ?? []).filter((p) => !p.repaid).reduce((a, p) => a + p.share, 0))

/** The entry to save for an add or an edit: a split one counts only what hasn't been paid back. */
function buildEntry(input: NewExpense, at: Date): ExpenseEntry & { id: string; category: Category } {
  const people = cleanNames(input.split ?? [])
  const base = {
    id: input.id,
    item: input.item.trim(),
    amount: input.amount,
    category: input.category,
    payment: input.payment,
    ...(input.payment === 'UPI' && input.upiApp ? { upiApp: input.upiApp } : {}),
    time: timeOfDay(at),
  }
  if (people.length === 0) return base
  const custom = people.every((p) => typeof p.share === 'number' && p.share > 0)
  const share = equalShare(input.amount, people.length)
  const split: SplitShare[] = people.map((p) => ({
    name: p.name,
    share: custom ? roundMoney(p.share!) : share,
    repaid: p.repaid === true,
    ...(p.repaid === true && p.repaidOn ? { repaidOn: p.repaidOn } : {}),
  }))
  if (split.reduce((a, p) => a + p.share, 0) > input.amount + 0.001) {
    throw new GraphError('data', 'Their shares add up to more than the amount. Nothing was saved.')
  }
  const back = split.filter((p) => p.repaid).reduce((a, p) => a + p.share, 0)
  return { ...base, amount: roundMoney(input.amount - back), fullAmount: input.amount, split }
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
    ...(typeof x.fullAmount === 'number' && parseSplit(x.split) ? { fullAmount: x.fullAmount, split: parseSplit(x.split) } : {}),
  }))
}

/**
 * Computes the cells to write for adding `entry` to the day's row, based on the row as it is
 * in Excel right now. Returns a patch where `null` means "leave this cell untouched".
 * Refuses (throws) rather than overwrite cells it can't interpret.
 */
export function mergeExpense(
  existing: Row | null,
  day: string,
  entry: ExpenseEntry & { category: Category },
  layout: ExpenseLayout = DEFAULT_LAYOUT,
): RowPatch {
  const patch: RowPatch = Array(layout.width).fill(null)
  const values = categoryValues(existing, layout)
  const details = rowDetails(existing, layout)
  if (!details.ok) throw invalidJsonError('Details')

  const i = CATEGORIES.indexOf(entry.category)
  const col = layout.cat[i]
  if (col === null || col === undefined) throw new GraphError('data', `The month's sheet has no ${entry.category} column. Nothing was changed.`)
  values[i] = roundMoney(values[i]! + entry.amount)

  if (!existing) {
    patch[0] = day // written as a text cell, so Excel never turns it into a date serial
    values.forEach((v, j) => {
      const c = layout.cat[j]
      if (c !== null && c !== undefined) patch[c] = v
    })
  } else {
    patch[col] = values[i]!
  }
  patch[layout.total] = roundMoney(values.reduce((a, b) => a + b, 0))
  patch[layout.details] = JSON.stringify([...details.items, entry])
  return patch
}

function snapshot(data: SheetData | null, day: string): ExpenseSnapshot {
  const layout = expenseLayout(data)
  let monthTotal = 0
  let today: Row | null = null
  for (const row of data?.rows ?? []) {
    const date = normaliseDateCell(row[0])
    if (!date) continue // header or stray rows
    monthTotal += rowTotal(row, layout)
    if (date === day) today = row
  }
  const details = rowDetails(today, layout)
  return {
    day,
    todayTotal: today ? rowTotal(today, layout) : 0,
    monthTotal: roundMoney(monthTotal),
    entries: details.ok ? toEntries(details.items) : [],
    detailsInvalid: !details.ok,
  }
}

export async function loadExpenses(now = new Date()): Promise<ExpenseSnapshot> {
  return snapshot((await readBook()).read(sheetName('Expenses', now)), dayKey(now))
}

/** Adds an expense and returns the snapshot of the day it went to (the day the screen is showing). */
export async function addExpense(input: NewExpense, now = new Date()): Promise<ExpenseSnapshot> {
  const at = input.at ?? now
  const name = sheetName('Expenses', at)
  const day = dayKey(at)
  const entry = buildEntry(input, at)

  // The change is always computed from the workbook as downloaded right now (never from UI state),
  // and re-computed from the newer version if the upload's If-Match check fails.
  return serialized(() =>
    transact((book) => {
      const written = writeEntry(book, at, entry)
      return { result: snapshot(written ?? book.read(name), day), changed: written !== null }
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
  const { data, layout } = ensureExpenseSheet(book, name)
  const found = findRow(data, (c) => normaliseDateCell(c) === day)

  const existingDetails = rowDetails(found?.row, layout)
  if (existingDetails.ok && containsId(existingDetails.items, entry.id)) return null // already saved by an earlier attempt

  const patch = mergeExpense(found?.row ?? null, day, entry, layout)
  const rowNumber = found?.rowNumber ?? nextRowNumber(data)
  const written = book.writeRow(name, rowNumber, patch, found?.row)
  return withRow(data, rowNumber, written)
}

/**
 * Removes one of the day's entries by id: takes its amount off its category and the Total,
 * and drops it from Details. A deleted autopay leaves `{ id, removed: true }` behind so the
 * daily catch-up doesn't add it again. Deleting something already gone changes nothing.
 */
export function removeExpense(
  existing: Row,
  id: string,
  layout: ExpenseLayout = DEFAULT_LAYOUT,
  { keepRow = false }: { keepRow?: boolean } = {},
): RowPatch | 'delete-row' | null {
  const details = rowDetails(existing, layout)
  if (!details.ok) throw invalidJsonError('Details')
  const index = details.items.findIndex((x) => isRecord(x) && x.id === id && x.removed !== true)
  if (index === -1) return null
  const entry = details.items[index] as Record<string, unknown>

  const values = categoryValues(existing, layout)
  const patch: RowPatch = Array(layout.width).fill(null)
  const i = CATEGORIES.indexOf(entry.category as Category)
  const col = i === -1 ? null : layout.cat[i]
  const amount = typeof entry.amount === 'number' ? entry.amount : (readNumber(entry.amount as string) ?? 0)
  if (col !== null && col !== undefined) {
    values[i] = Math.max(0, roundMoney(values[i]! - amount))
    patch[col] = values[i]!
  }
  patch[layout.total] = roundMoney(values.reduce((a, b) => a + b, 0))
  const rest = [...details.items]
  if (entry.auto === true) rest[index] = { id, removed: true }
  else rest.splice(index, 1)
  // Nothing left that day (and no amounts typed straight into Excel): drop the whole row,
  // unless the caller is about to put something back in it (an edit on the same day).
  if (!keepRow && rest.length === 0 && values.every((v) => v === 0)) return 'delete-row'
  patch[layout.details] = JSON.stringify(rest)
  return patch
}

export function deleteExpense(id: string, now = new Date()): Promise<ExpenseSnapshot> {
  const name = sheetName('Expenses', now)
  const day = dayKey(now)
  return serialized(() =>
    transact((book) => {
      const data = book.read(name)
      const found = data && findRow(data, (c) => normaliseDateCell(c) === day)
      const patch = found ? removeExpense(found.row, id, expenseLayout(data)) : null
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

export interface ExpenseUpdate extends NewExpense {
  /** The entry being edited, and the day it's on. */
  originalId: string
  originalDay: Date
}

const sameEntry = (x: Record<string, unknown>, e: ExpenseEntry) =>
  x.item === e.item &&
  Number(x.amount) === e.amount &&
  x.category === e.category &&
  (x.payment ?? undefined) === e.payment &&
  (x.upiApp ?? undefined) === e.upiApp &&
  x.time === e.time &&
  (x.fullAmount ?? undefined) === e.fullAmount &&
  JSON.stringify(x.split ?? null) === JSON.stringify(e.split ?? null)

/**
 * Replaces an entry with its edited version, in one upload: takes the original out of its day
 * (and its amount off that day's totals) and adds the new version to the day it now belongs to,
 * which may be another day or month. Returns the snapshot of that day.
 *
 * Safe to retry: an original that's already gone isn't removed again, and a new version already
 * in place isn't added again. `id` stays the original's for an ordinary entry; an autopay or
 * subscription entry gets a new one, because its original id stays behind as the "removed" marker
 * that stops it being added again.
 */
export async function updateExpense(input: ExpenseUpdate, now = new Date()): Promise<ExpenseSnapshot> {
  const at = input.at ?? now
  const name = sheetName('Expenses', at)
  const day = dayKey(at)
  const entry = buildEntry(input, at)
  const fromName = sheetName('Expenses', input.originalDay)
  const fromDay = dayKey(input.originalDay)
  const sameDay = fromDay === day

  return serialized(() =>
    transact((book) => {
      let changed = false
      const data = book.read(fromName)
      const found = data && findRow(data, (c) => normaliseDateCell(c) === fromDay)
      if (data && found) {
        const layout = expenseLayout(data)
        const details = rowDetails(found.row, layout)
        if (!details.ok) throw invalidJsonError('Details')
        const current = details.items.find((x): x is Record<string, unknown> => isRecord(x) && x.id === input.originalId && x.removed !== true)
        // Already the new version (a retry after the first attempt went through): leave it.
        const alreadyDone = current && input.id === input.originalId && sameDay && sameEntry(current, entry)
        if (current && !alreadyDone) {
          const patch = removeExpense(found.row, input.originalId, layout, { keepRow: sameDay })
          if (patch === 'delete-row') book.deleteRow(fromName, found.rowNumber)
          else if (patch) book.writeRow(fromName, found.rowNumber, patch, found.row)
          changed = true
        }
      }
      if (writeEntry(book, at, entry)) changed = true
      return { result: snapshot(book.read(name), day), changed }
    }),
  )
}

/** A split expense with someone still to pay you back, wherever it is in the workbook. */
export interface OwedSplit {
  id: string
  /** "dd/mm/yyyy" */
  day: string
  item: string
  category: string
  fullAmount: number
  /** What it counts as now: fullAmount minus what's been paid back. */
  amount: number
  split: SplitShare[]
}

const toOwed = (e: ExpenseEntry, day: string): OwedSplit | null =>
  e.id && e.split && e.fullAmount !== undefined
    ? { id: e.id, day, item: e.item || e.category, category: e.category, fullAmount: e.fullAmount, amount: e.amount, split: e.split }
    : null

/** Every split expense someone hasn't paid back yet, newest first, across all months. */
export function owedSplits(book: Book): OwedSplit[] {
  const out: OwedSplit[] = []
  for (const name of book.sheetNames) {
    if (!/ - Expenses$/.test(name)) continue
    const data = book.read(name)
    const layout = expenseLayout(data)
    for (const row of data?.rows ?? []) {
      const day = normaliseDateCell(row[0])
      if (!day) continue
      const details = rowDetails(row, layout)
      if (!details.ok) continue
      for (const e of toEntries(details.items)) {
        const owed = toOwed(e, day)
        if (owed && stillOwed(owed.split) > 0) out.push(owed)
      }
    }
  }
  const time = (d: string) => fromDayKey(d).getTime()
  return out.sort((a, b) => time(b.day) - time(a.day))
}

export async function loadOwed(): Promise<OwedSplit[]> {
  return owedSplits(await readBook())
}

/**
 * Marks one person's share of a split expense as paid back (or not): the share comes off (or goes
 * back on) the day's category and Total, so your spending is only what was really yours. Setting
 * it to what it already is changes nothing, so a retry is safe. Returns the expense as it is now.
 */
export function setRepaid(input: { id: string; day: string; name: string; repaid: boolean }, now = new Date()): Promise<OwedSplit> {
  const date = fromDayKey(input.day)
  const name = sheetName('Expenses', date)
  return serialized(() =>
    transact((book) => {
      const data = book.read(name)
      const found = data && findRow(data, (c) => normaliseDateCell(c) === input.day)
      const layout = expenseLayout(data)
      const details = rowDetails(found?.row, layout)
      if (!details.ok) throw invalidJsonError('Details')
      const index = details.items.findIndex((x) => isRecord(x) && x.id === input.id && x.removed !== true)
      const entry = index === -1 ? null : toEntries([details.items[index]])[0]
      if (!data || !found || !entry?.split || entry.fullAmount === undefined) {
        throw new GraphError('data', "That expense isn't in Excel any more. Nothing was changed.")
      }
      // The day they paid you back is kept with the tick (and dropped when it's unticked).
      const split = entry.split.map((p): SplitShare => {
        if (p.name !== input.name || p.repaid === input.repaid) return p
        return input.repaid ? { name: p.name, share: p.share, repaid: true, repaidOn: dayKey(now) } : { name: p.name, share: p.share, repaid: false }
      })
      const amount = roundMoney(entry.fullAmount - split.filter((p) => p.repaid).reduce((a, p) => a + p.share, 0))
      const result = toOwed({ ...entry, split, amount }, input.day)!
      const delta = roundMoney(amount - entry.amount)
      if (delta === 0 && JSON.stringify(split) === JSON.stringify(entry.split)) return { result, changed: false }

      const values = categoryValues(found.row, layout)
      const patch: RowPatch = Array(layout.width).fill(null)
      const i = CATEGORIES.indexOf(entry.category as Category)
      const col = i === -1 ? null : layout.cat[i]
      if (col !== null && col !== undefined) {
        values[i] = Math.max(0, roundMoney(values[i]! + delta))
        patch[col] = values[i]!
      }
      patch[layout.total] = roundMoney(values.reduce((a, b) => a + b, 0))
      const items = [...details.items]
      items[index] = { ...(items[index] as Record<string, unknown>), amount, split }
      patch[layout.details] = JSON.stringify(items)
      book.writeRow(name, found.rowNumber, patch, found.row)
      return { result, changed: true }
    }),
  )
}
