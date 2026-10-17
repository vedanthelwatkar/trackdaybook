/**
 * Extra income (freelance payments and the like), kept in an "Income" sheet in the workbook, one
 * row per payment, so it can be read and edited in Excel too. It never touches the Expenses sheets.
 *
 * Part of a payment can be passed on (received ₹12,000, sent ₹9,000 of it to someone): each such
 * deduction is listed in the row's Deductions JSON, and only what's kept counts as income. It
 * isn't spending either, so it never goes near the Expenses sheets.
 */
import { dayKey, fromDayKey, normaliseDateCell } from '../lib/dates'
import { roundMoney } from '../lib/money'
import { isRecord, readJsonArray, readNumber } from './cells'
import { GraphError } from './graphClient'
import { findRow, nextRowNumber, type Row, type RowPatch } from './sheets'
import { readBook, serialized, transact, type Book } from './workbook'

export const INCOME_SHEET = 'Income'
export const INCOME_HEADERS = ['ID', 'Date', 'From', 'Amount', 'Received via', 'Deducted', 'Kept', 'Deductions']
const DEDUCTED = 5
const KEPT = 6
const DEDUCTIONS = 7
export const INCOME_METHODS = ['UPI', 'Bank transfer', 'Cash', 'Other'] as const
export type IncomeMethod = (typeof INCOME_METHODS)[number]

export interface Income {
  /** Client-generated, so a retried save is never recorded twice. */
  id: string
  /** "dd/mm/yyyy" */
  day: string
  /** Who paid, or what for: "Logo for Acme". */
  source: string
  amount: number
  via?: string
  /** What was passed on out of it, oldest first. */
  deductions: Deduction[]
  deducted: number
  /** amount minus deducted: what counts as income. */
  kept: number
  /** The Deductions cell isn't valid JSON: shown as is, never written over. */
  deductionsInvalid?: boolean
}

export interface Deduction {
  id: string
  /** Who it went to, or what for. */
  to: string
  amount: number
  /** "dd/mm/yyyy" */
  day: string
}

export interface NewDeduction {
  id: string
  to: string
  amount: number
  at?: Date
}

export interface NewIncome {
  id: string
  amount: number
  source: string
  via: IncomeMethod
  /** When it came in; defaults to now. */
  at?: Date
  /** Passed straight on, recorded with it. */
  deduction?: NewDeduction
}

/** One sheet row, or null for the header, blank rows and anything that doesn't make sense. */
function parseRow(row: Row): Income | null {
  const [id, dateCell, source, amountCell, via] = row
  if (typeof id !== 'string' || !id.trim() || id === 'ID') return null
  const day = normaliseDateCell(dateCell)
  const amount = readNumber(amountCell)
  if (!day || !amount || amount <= 0) return null
  const cell = readJsonArray(row[DEDUCTIONS])
  const deductions = cell.ok ? cell.items.filter(isRecord).map(parseDeduction).filter((d): d is Deduction => d !== null) : []
  // Without readable deductions, trust the Deducted column as typed in Excel.
  const deducted = cell.ok ? roundMoney(deductions.reduce((a, d) => a + d.amount, 0)) : (readNumber(row[DEDUCTED]) ?? 0)
  return {
    id: id.trim(),
    day,
    source: typeof source === 'string' ? source.trim() : String(source ?? ''),
    amount: roundMoney(amount),
    ...(typeof via === 'string' && via.trim() ? { via: via.trim() } : {}),
    deductions,
    deducted,
    kept: roundMoney(amount - deducted),
    ...(cell.ok ? {} : { deductionsInvalid: true }),
  }
}

function parseDeduction(x: Record<string, unknown>): Deduction | null {
  const amount = typeof x.amount === 'number' ? x.amount : readNumber(x.amount as string)
  if (typeof x.id !== 'string' || !amount || amount <= 0) return null
  return { id: x.id, to: typeof x.to === 'string' ? x.to : '', amount: roundMoney(amount), day: normaliseDateCell(x.day) ?? '' }
}

/** Deducted, Kept and Deductions cells for a row with these deductions. */
function deductionCells(amount: number, deductions: Deduction[]): RowPatch {
  const deducted = roundMoney(deductions.reduce((a, d) => a + d.amount, 0))
  const patch: RowPatch = Array(INCOME_HEADERS.length).fill(null)
  patch[DEDUCTED] = deducted
  patch[KEPT] = roundMoney(amount - deducted)
  patch[DEDUCTIONS] = JSON.stringify(deductions)
  return patch
}

/** The Income sheet, with the deduction columns added to a sheet from before they existed. */
function ensureIncomeSheet(book: Book) {
  const data = book.ensureSheet(INCOME_SHEET, INCOME_HEADERS)
  const header = data.rows[0] ?? []
  if (INCOME_HEADERS.some((h, i) => header[i] !== h && (header[i] === undefined || header[i] === ''))) {
    book.writeRow(INCOME_SHEET, data.startRow, INCOME_HEADERS.map((h, i) => (header[i] === undefined || header[i] === '' ? h : null)))
  }
  return book.read(INCOME_SHEET)!
}

function toDeduction(d: NewDeduction, now: Date): Deduction {
  return { id: d.id, to: d.to.trim(), amount: roundMoney(d.amount), day: dayKey(d.at ?? now) }
}

const tooMuch = (left: number) =>
  new GraphError('data', `That's more than what's left of this payment (₹${left.toLocaleString('en-IN')}). Nothing was changed.`)

const time = (i: Income) => fromDayKey(i.day).getTime()

/** Every payment in the workbook, newest first. */
export function readIncome(book: Book): Income[] {
  const rows = book.read(INCOME_SHEET)?.rows ?? []
  return rows
    .map(parseRow)
    .filter((i): i is Income => i !== null)
    .sort((a, b) => time(b) - time(a))
}

/** The payments that came in during one month (`month` 0-11) or, without it, one year. */
export function incomeIn(list: Income[], year: number, month?: number): Income[] {
  return list.filter((i) => {
    const d = fromDayKey(i.day)
    return d.getFullYear() === year && (month === undefined || d.getMonth() === month)
  })
}

export async function loadIncome(): Promise<Income[]> {
  return readIncome(await readBook())
}

/** Records a payment (once, even when retried) and returns the updated list. */
export function addIncome(input: NewIncome, now = new Date()): Promise<Income[]> {
  return serialized(() =>
    transact((book) => {
      if (readIncome(book).some((i) => i.id === input.id)) return { result: readIncome(book), changed: false }
      const deductions = input.deduction ? [toDeduction(input.deduction, input.at ?? now)] : []
      if (deductions[0] && deductions[0].amount > input.amount) throw tooMuch(input.amount)
      const data = ensureIncomeSheet(book)
      const cells = deductionCells(input.amount, deductions)
      book.writeRow(INCOME_SHEET, nextRowNumber(data), [
        input.id,
        dayKey(input.at ?? now), // text, like the Expenses Date column, so Excel never turns it into a serial
        input.source.trim(),
        input.amount,
        input.via,
        ...cells.slice(DEDUCTED),
      ])
      return { result: readIncome(book), changed: true }
    }),
  )
}

export function removeIncome(id: string): Promise<Income[]> {
  return serialized(() =>
    transact((book) => {
      const data = book.read(INCOME_SHEET)
      const found = data && findRow(data, (c) => typeof c === 'string' && c.trim() === id)
      if (!found) return { result: readIncome(book), changed: false }
      book.deleteRow(INCOME_SHEET, found.rowNumber)
      return { result: readIncome(book), changed: true }
    }),
  )
}

/** Change one payment's deductions; the rest of its row is left as it is. */
function changeDeductions(incomeId: string, change: (income: Income) => Deduction[] | null): Promise<Income[]> {
  return serialized(() =>
    transact((book) => {
      const data = book.read(INCOME_SHEET)
      const found = data && findRow(data, (c) => typeof c === 'string' && c.trim() === incomeId)
      const income = found ? parseRow(found.row) : null
      if (!found || !income) throw new GraphError('data', "That payment isn't in Excel any more. Nothing was changed.")
      if (income.deductionsInvalid) {
        throw new GraphError('data', "This payment's Deductions cell in Excel isn't valid JSON. Fix it in Excel. Daybook won't overwrite it.")
      }
      const next = change(income)
      if (!next) return { result: readIncome(book), changed: false }
      ensureIncomeSheet(book)
      book.writeRow(INCOME_SHEET, found.rowNumber, deductionCells(income.amount, next), found.row)
      return { result: readIncome(book), changed: true }
    }),
  )
}

/** Records part of a payment as passed on (once, even when retried); it can't exceed what's left. */
export async function addDeduction(incomeId: string, input: NewDeduction, now = new Date()): Promise<Income[]> {
  return changeDeductions(incomeId, (income) => {
    if (income.deductions.some((d) => d.id === input.id)) return null
    if (input.amount > income.kept + 0.001) throw tooMuch(income.kept)
    return [...income.deductions, toDeduction(input, now)]
  })
}

export function removeDeduction(incomeId: string, deductionId: string): Promise<Income[]> {
  return changeDeductions(incomeId, (income) =>
    income.deductions.some((d) => d.id === deductionId) ? income.deductions.filter((d) => d.id !== deductionId) : null,
  )
}
