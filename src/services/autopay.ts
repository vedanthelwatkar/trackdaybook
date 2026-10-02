import { dayKey, normaliseDateCell, sheetName } from '../lib/dates'
import { isRecord, readJsonArray } from './cells'
import { DETAILS_COL, loadExpenses, writeEntry, type Category, type ExpenseSnapshot, type PaymentMethod, type UpiApp } from './expenses'
import { isGraphError } from './graphClient'
import { findRow } from './sheets'
import { serialized, transact } from './workbook'

/** A fixed amount that leaves your account every day on its own, e.g. a UPI autopay. */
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
export function applyAutopays(now = new Date()): Promise<number> {
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate())
  const due = autopays.filter((a) => a.firstDay <= today)
  if (due.length === 0) return Promise.resolve(0)

  return serialized(() =>
    transact((book) => {
      let added = 0
      for (const a of due) {
        const earliest = new Date(today.getFullYear(), today.getMonth(), today.getDate() - MAX_CATCH_UP_DAYS)
        const start = a.firstDay > earliest ? a.firstDay : earliest
        for (let d = new Date(start.getFullYear(), start.getMonth(), start.getDate()); d <= today; d.setDate(d.getDate() + 1)) {
          const day = dayKey(d)
          const data = book.read(sheetName('Expenses', d))
          const row = data ? findRow(data, (c) => normaliseDateCell(c) === day)?.row : undefined
          const details = readJsonArray(row?.[DETAILS_COL])
          if (!details.ok) continue
          const id = autopayId(a, day)
          const already = details.items.filter(isRecord).some((x) => x.id === id || matchesByHand(x, a))
          if (already) continue
          try {
            const entry = { id, item: a.item, amount: a.amount, category: a.category, payment: a.payment, time: '00:00', auto: true }
            writeEntry(book, new Date(d), a.upiApp ? { ...entry, upiApp: a.upiApp } : entry)
            added++
          } catch (e) {
            if (!isGraphError(e, 'data')) throw e
            console.warn(`[autopay] skipped ${a.key} on ${day}`, e) // unreadable row: never overwrite it
          }
        }
      }
      return { result: added, changed: added > 0 }
    }),
  )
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
  return loadExpenses(day)
}
