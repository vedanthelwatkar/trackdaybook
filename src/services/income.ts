/**
 * Extra income (freelance payments and the like), kept in an "Income" sheet in the workbook, one
 * row per payment, so it can be read and edited in Excel too. It never touches the Expenses sheets.
 */
import { dayKey, fromDayKey, normaliseDateCell } from '../lib/dates'
import { roundMoney } from '../lib/money'
import { readNumber } from './cells'
import { findRow, nextRowNumber, type Row } from './sheets'
import { readBook, serialized, transact, type Book } from './workbook'

export const INCOME_SHEET = 'Income'
export const INCOME_HEADERS = ['ID', 'Date', 'From', 'Amount', 'Received via']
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
}

export interface NewIncome {
  id: string
  amount: number
  source: string
  via: IncomeMethod
  /** When it came in; defaults to now. */
  at?: Date
}

/** One sheet row, or null for the header, blank rows and anything that doesn't make sense. */
function parseRow(row: Row): Income | null {
  const [id, dateCell, source, amountCell, via] = row
  if (typeof id !== 'string' || !id.trim() || id === 'ID') return null
  const day = normaliseDateCell(dateCell)
  const amount = readNumber(amountCell)
  if (!day || !amount || amount <= 0) return null
  return {
    id: id.trim(),
    day,
    source: typeof source === 'string' ? source.trim() : String(source ?? ''),
    amount: roundMoney(amount),
    ...(typeof via === 'string' && via.trim() ? { via: via.trim() } : {}),
  }
}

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
      const data = book.ensureSheet(INCOME_SHEET, INCOME_HEADERS)
      book.writeRow(INCOME_SHEET, nextRowNumber(data), [
        input.id,
        dayKey(input.at ?? now), // text, like the Expenses Date column, so Excel never turns it into a serial
        input.source.trim(),
        input.amount,
        input.via,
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
