/**
 * Recurring monthly subscriptions (Netflix on the 5th, …), kept in a "Subscriptions" sheet in the
 * workbook so they can be read and edited in Excel too. Each one is added to the Expenses sheets on
 * its day by the same catch-up that adds autopays (see autopay.ts), as a "Subscriptions" expense.
 */
import { dayKey, normaliseDateCell } from '../lib/dates'
import { roundMoney } from '../lib/money'
import type { Autopay } from './autopay'
import { readNumber } from './cells'
import { PAYMENT_METHODS, UPI_APPS, type PaymentMethod, type UpiApp } from './expenses'
import { findRow, nextRowNumber, type Row } from './sheets'
import { readBook, serialized, transact, type Book } from './workbook'

export const SUBSCRIPTIONS_SHEET = 'Subscriptions'
export const SUBSCRIPTION_HEADERS = ['ID', 'Name', 'Amount', 'Day', 'Payment', 'UPI app', 'Starts']

export interface Subscription {
  /** Stable, so renaming one never charges a day twice. */
  id: string
  name: string
  amount: number
  /** Day of the month it's charged (1-31; past the end of a short month means its last day). */
  day: number
  payment: PaymentMethod
  upiApp?: UpiApp
  /** First day it can be charged (the day it was added). */
  start: Date
}

export type NewSubscription = Omit<Subscription, 'start'>

function parseDay(cell: unknown): Date | null {
  const key = normaliseDateCell(cell)
  return key ? new Date(Number(key.slice(6)), Number(key.slice(3, 5)) - 1, Number(key.slice(0, 2))) : null
}

/** One sheet row, or null for the header, blank rows and anything that doesn't make sense. */
function parseRow(row: Row): Subscription | null {
  const [id, name, amountCell, dayCell, paymentCell, upiCell, startCell] = row
  if (typeof id !== 'string' || !id.trim() || id === 'ID') return null
  const amount = readNumber(amountCell)
  const day = readNumber(dayCell)
  const start = parseDay(startCell)
  if (typeof name !== 'string' || !name.trim() || !amount || amount <= 0 || !day || !start) return null
  if (!Number.isInteger(day) || day < 1 || day > 31) return null
  const payment = (PAYMENT_METHODS as readonly string[]).includes(String(paymentCell)) ? (paymentCell as PaymentMethod) : 'UPI'
  const upiApp = payment === 'UPI' && (UPI_APPS as readonly string[]).includes(String(upiCell)) ? (upiCell as UpiApp) : undefined
  return { id: id.trim(), name: name.trim(), amount: roundMoney(amount), day, payment, upiApp, start }
}

export function readSubscriptions(book: Book): Subscription[] {
  const data = book.read(SUBSCRIPTIONS_SHEET)
  return (data?.rows ?? []).map(parseRow).filter((s): s is Subscription => s !== null)
}

/** The autopay that adds a subscription on its day each month. */
export function subscriptionAutopay(s: Subscription): Autopay {
  return {
    key: `sub-${s.id}`,
    item: s.name,
    amount: s.amount,
    category: 'Subscriptions',
    payment: s.payment,
    ...(s.upiApp ? { upiApp: s.upiApp } : {}),
    firstDay: s.start,
    dayOfMonth: s.day,
  }
}

/** The next day it will be charged, today included. */
export function nextCharge(s: Pick<Subscription, 'day' | 'start'>, today = new Date()): Date {
  const from = s.start > today ? s.start : new Date(today.getFullYear(), today.getMonth(), today.getDate())
  for (let m = 0; ; m++) {
    const first = new Date(from.getFullYear(), from.getMonth() + m, 1)
    const last = new Date(first.getFullYear(), first.getMonth() + 1, 0).getDate()
    const due = new Date(first.getFullYear(), first.getMonth(), Math.min(s.day, last))
    if (due >= from) return due
  }
}

export async function loadSubscriptions(): Promise<Subscription[]> {
  return readSubscriptions(await readBook())
}

/** Adds a subscription (once, even when retried); its first charge is its next day from today on. */
export function addSubscription(input: NewSubscription, now = new Date()): Promise<Subscription[]> {
  return serialized(() =>
    transact((book) => {
      if (readSubscriptions(book).some((s) => s.id === input.id)) return { result: readSubscriptions(book), changed: false }
      const data = book.ensureSheet(SUBSCRIPTIONS_SHEET, SUBSCRIPTION_HEADERS)
      book.writeRow(SUBSCRIPTIONS_SHEET, nextRowNumber(data), [
        input.id,
        input.name.trim(),
        input.amount,
        input.day,
        input.payment,
        input.payment === 'UPI' ? (input.upiApp ?? '') : '',
        dayKey(now), // text, like the Date column, so Excel never turns it into a serial
      ])
      return { result: readSubscriptions(book), changed: true }
    }),
  )
}

/** Stops a subscription: no more charges from now on. Charges already added stay in their days. */
export function removeSubscription(id: string): Promise<Subscription[]> {
  return serialized(() =>
    transact((book) => {
      const data = book.read(SUBSCRIPTIONS_SHEET)
      const found = data && findRow(data, (c) => typeof c === 'string' && c.trim() === id)
      if (!found) return { result: readSubscriptions(book), changed: false }
      book.deleteRow(SUBSCRIPTIONS_SHEET, found.rowNumber)
      return { result: readSubscriptions(book), changed: true }
    }),
  )
}
