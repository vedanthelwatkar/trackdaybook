import { dayKey, normaliseDateCell, sheetName } from '../lib/dates'
import { isRecord } from './cells'
import { expenseLayout, loadExpenses, rowDetails, writeEntry, type Category, type ExpenseSnapshot, type PaymentMethod, type UpiApp } from './expenses'
import { usingConfiguredFile } from './driveFile'
import { isGraphError } from './graphClient'
import { readSubscriptions, subscriptionAutopay } from './subscriptions'
import { findRow } from './sheets'
import { ensureMonthSheetOrder, readBook, serialized, transact, type Book } from './workbook'

/**
 * A fixed amount that leaves your account on its own: every day (a UPI autopay), or on one day
 * of every month (a subscription, see subscriptions.ts).
 */
export interface Autopay {
  /** Stable name; part of each entry's id, so a day is never charged twice (across devices too). */
  key: string
  item: string
  amount: number
  category: Category
  payment: PaymentMethod
  upiApp?: UpiApp
  /** First day it's added automatically. */
  firstDay: Date
  /** Monthly on this day (1-31; the 31st means the last day of shorter months). Daily when unset. */
  dayOfMonth?: number
}

let autopays: Autopay[] = [
  // ₹70 a day into Jar via GPay autopay. 30/09/2026 was entered by hand, so it starts the day after.
  { key: 'jar', item: 'Jar', amount: 70, category: 'Savings', payment: 'UPI', upiApp: 'GPay', firstDay: new Date(2026, 9, 1) },
]

/** Replaces the autopay list (mock mode and tests). */
export function setAutopays(list: Autopay[]) {
  autopays = list
}

export const autopayId = (a: Autopay, day: string) => `autopay:${a.key}:${day}`

/** Never walk back further than this, whatever `firstDay` says. */
const MAX_CATCH_UP_DAYS = 366

/**
 * Adds every autopay to every day from its `firstDay` up to today that doesn't have it yet,
 * including days the app wasn't opened, in a single upload. A day is left alone when it
 * already has the autopay (by id) or a matching entry typed in by hand, or when its row
 * can't be read safely (invalid JSON, text in an amount cell).
 */
export async function applyAutopays(now = new Date()): Promise<number> {
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate())
  // Almost every launch has nothing to add: check the shared read-only copy first, and only
  // parse a copy to change (and upload) when an autopay is actually missing.
  if (missingAutopays(await readBook(), today).length === 0) return 0

  return serialized(() =>
    transact((book) => {
      let added = 0
      for (const { a, d, id } of missingAutopays(book, today)) {
        try {
          const entry = { id, item: a.item, amount: a.amount, category: a.category, payment: a.payment, time: '00:00', auto: true }
          writeEntry(book, d, a.upiApp ? { ...entry, upiApp: a.upiApp } : entry)
          added++
        } catch (e) {
          if (!isGraphError(e, 'data')) throw e
          console.warn(`[autopay] skipped ${a.key} on ${dayKey(d)}`, e) // unreadable row: never overwrite it
        }
      }
      return { result: added, changed: added > 0 }
    }),
  )
}

/** Is `a` charged on day `d`? */
function isDue(a: Autopay, d: Date): boolean {
  if (a.dayOfMonth === undefined) return true
  const lastDay = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate()
  return d.getDate() === Math.min(a.dayOfMonth, lastDay)
}

/** The built-in autopays plus the subscriptions listed in the workbook. */
function allAutopays(book: Book): Autopay[] {
  // The built-in ones are the configured file owner's; a workbook Daybook made for another account gets only its subscriptions.
  return [...(usingConfiguredFile() ? autopays : []), ...readSubscriptions(book).map(subscriptionAutopay)]
}

/** Every (autopay, day) up to `today` that the workbook doesn't have yet. Reads only. */
function missingAutopays(book: Book, today: Date): { a: Autopay; d: Date; id: string }[] {
  const missing: { a: Autopay; d: Date; id: string }[] = []
  const earliest = new Date(today.getFullYear(), today.getMonth(), today.getDate() - MAX_CATCH_UP_DAYS)
  const sheets = new Map<string, ReturnType<Book['read']>>() // each month sheet read once
  const read = (name: string) => {
    if (!sheets.has(name)) sheets.set(name, book.read(name))
    return sheets.get(name)!
  }
  for (const a of allAutopays(book).filter((x) => x.firstDay <= today)) {
    const start = a.firstDay > earliest ? a.firstDay : earliest
    for (let d = new Date(start.getFullYear(), start.getMonth(), start.getDate()); d <= today; d.setDate(d.getDate() + 1)) {
      if (!isDue(a, d)) continue
      const day = dayKey(d)
      const data = read(sheetName('Expenses', d))
      const row = data ? findRow(data, (c) => normaliseDateCell(c) === day)?.row : undefined
      const details = rowDetails(row, expenseLayout(data))
      if (!details.ok) continue
      const id = autopayId(a, day)
      if (details.items.filter(isRecord).some((x) => x.id === id || matchesByHand(x, a))) continue
      missing.push({ a, d: new Date(d), id })
    }
  }
  return missing
}

function matchesByHand(x: Record<string, unknown>, a: Autopay) {
  return (
    typeof x.item === 'string' &&
    x.item.trim().toLowerCase() === a.item.toLowerCase() &&
    x.category === a.category &&
    Number(x.amount) === a.amount
  )
}

/** A day's expenses (today by default), after catching up on any autopays. An autopay failure never blocks loading. */
export async function loadExpensesWithAutopay(now = new Date(), day = now): Promise<ExpenseSnapshot> {
  try {
    await applyAutopays(now)
  } catch (e) {
    if (isGraphError(e, 'auth')) throw e
    console.warn('[autopay] not applied this time', e)
  }
  try {
    await ensureMonthSheetOrder()
  } catch (e) {
    if (isGraphError(e, 'auth')) throw e
    console.warn('[workbook] sheet order not fixed this time', e) // cosmetic: never blocks loading
  }
  return loadExpenses(day)
}
