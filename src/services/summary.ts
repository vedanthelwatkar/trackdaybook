/**
 * Month and year summaries for the Summary tab, computed from the copy of the workbook the other
 * tabs already loaded (no extra download), reading only the month sheets the period covers.
 */
import { monthLabel, normaliseDateCell, sheetName } from '../lib/dates'
import { roundMoney } from '../lib/money'
import { isRecord, readJsonArray, readNumber } from './cells'
import {
  CATEGORIES,
  expenseLayout,
  PAYMENT_METHODS,
  rowCategory,
  rowDetails,
  rowTotal as sheetRowTotal,
  type Category,
  type ExpenseLayout,
  type PaymentMethod,
} from './expenses'
import { balanceIn, readBalances } from './balance'
import { incomeIn, readIncome, type Income } from './income'
import { readBook, type Book } from './workbook'


export type Period = { kind: 'month'; year: number; month: number } | { kind: 'year'; year: number }

export const NOT_RECORDED = 'Not recorded'
export type PaymentKey = PaymentMethod | typeof NOT_RECORDED

/** One point of the over-time chart: a day of the month, or a month of the year. */
export interface Bucket {
  /** Axis label: "1".."31" or "Jan".."Dec". */
  label: string
  /** Longer label for tooltips and the table: "Fri 2 Oct" or "Oct 2026". */
  title: string
  value: number
  /** Still to come (later this month/year): drawn empty, not as zero. */
  future: boolean
}

export interface ExpenseSummary {
  total: number
  /** Total excluding the Savings column: money that actually left. */
  spent: number
  saved: number
  previousTotal: number | null
  entries: number
  /** Days in the period with any spending. */
  activeDays: number
  /** Total ÷ days elapsed in the period. */
  perDay: number
  biggest: { title: string; value: number } | null
  byCategory: { category: Category; amount: number }[]
  byPayment: { method: PaymentKey; amount: number }[]
  /** Average per weekday, Monday first, over the days elapsed. */
  byWeekday: { label: string; value: number }[]
  overTime: Bucket[]
  top: { item: string; category: string; amount: number; date: string }[]
  /** Day rows whose Details cell couldn't be read (their totals still count). */
  unreadableDays: number
}

export interface StudySummary {
  minutes: number
  previousMinutes: number | null
  sessions: number
  activeDays: number
  /** Average minutes per day studied. */
  perActiveDay: number
  longestStreak: number
  overTime: Bucket[]
  topics: { topic: string; minutes: number }[]
}

export interface Summary {
  period: Period
  label: string
  previousLabel: string
  /** Everything, savings included. */
  expenses: ExpenseSummary
  /** The same with the Savings column and Savings entries left out: money actually spent. */
  spending: ExpenseSummary
  study: StudySummary
  income: IncomeSummary
  money: MoneySummary
}

/**
 * One month's money: what you had (the starting balance you typed plus extra income kept), what
 * left through your entries (spending and savings), and what's left. Once the next month's balance
 * is typed in, "left" is the bank balance you typed then, and anything you didn't log shows as the
 * difference; until then it's what you had minus what you logged.
 */
export interface MonthMoney {
  /** "Dec 2026" */
  month: string
  /** "December 2026" */
  title: string
  /** Starting balance: bank balance + salary as typed. */
  start: number
  salary: number
  extra: number
  had: number
  /** Everything logged that month, savings included: it all left the account. */
  spent: number
  left: number
  /** 'actual': the bank balance typed on the last day; 'estimate': had minus logged spending. */
  leftIs: 'actual' | 'estimate'
  /** Had − spent − actual left, when positive: money that went without being logged. */
  unlogged: number
  /** Days still to come in the month, today included (0 once it's over). */
  daysLeft: number
}

export interface MoneySummary {
  /** Months of the period that have a starting balance, oldest first. */
  months: MonthMoney[]
}

export interface IncomeSummary {
  /** What was kept: received minus what was passed on. */
  total: number
  received: number
  /** Passed on to others out of what was received. */
  deducted: number
  /** The period before; null when the workbook has no income recorded at all. */
  previousTotal: number | null
  count: number
  /** Totals by who paid (or what for), biggest first. */
  bySource: { source: string; amount: number }[]
}

function summarizeIncome(book: Book, period: Period): IncomeSummary {
  const all = readIncome(book)
  const inPeriod = (p: Period) => incomeIn(all, p.year, p.kind === 'month' ? p.month : undefined)
  const now = inPeriod(period)
  const sources = new Map<string, { source: string; amount: number }>()
  for (const i of now) {
    const name = i.source || 'Other'
    const key = name.toLowerCase()
    const s = sources.get(key) ?? { source: name, amount: 0 }
    s.amount = roundMoney(s.amount + i.kept)
    sources.set(key, s)
  }
  const sum = (l: Income[], of: (i: Income) => number = (i) => i.kept) => roundMoney(l.reduce((a, i) => a + of(i), 0))
  return {
    total: sum(now),
    received: sum(now, (i) => i.amount),
    deducted: sum(now, (i) => i.deducted),
    previousTotal: all.length === 0 ? null : sum(inPeriod(previousPeriod(period))),
    count: now.length,
    bySource: [...sources.values()].filter((x) => x.amount > 0).sort((a, b) => b.amount - a.amount),
  }
}

function summarizeMoney(book: Book, period: Period, today: Date): MoneySummary {
  const balances = readBalances(book)
  const income = readIncome(book)
  const t = startOfDay(today)
  const months: MonthMoney[] = []
  for (const first of monthsOf(period)) {
    const b = balanceIn(balances, first)
    if (!b || first > t) continue
    const last = new Date(first.getFullYear(), first.getMonth() + 1, 0)
    const extra = roundMoney(incomeIn(income, first.getFullYear(), first.getMonth()).reduce((a, i) => a + i.kept, 0))
    const had = roundMoney(b.start + extra)
    const spent = expenseTotal(book, { kind: 'month', year: first.getFullYear(), month: first.getMonth() }, true)
    // The next month's balance, typed on this month's last day, says what was really left.
    const next = balanceIn(balances, new Date(first.getFullYear(), first.getMonth() + 1, 1))
    const left = next ? next.carried : roundMoney(had - spent)
    months.push({
      month: b.month,
      title: periodLabel({ kind: 'month', year: first.getFullYear(), month: first.getMonth() }),
      start: b.start,
      salary: b.salary,
      extra,
      had,
      spent,
      left,
      leftIs: next ? 'actual' : 'estimate',
      unlogged: next ? Math.max(0, roundMoney(had - spent - next.carried)) : 0,
      daysLeft: t > last ? 0 : Math.round((last.getTime() - t.getTime()) / 86_400_000) + 1,
    })
  }
  return { months }
}

const MONTHS_LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
const WEEKDAYS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun']

export function periodLabel(p: Period): string {
  return p.kind === 'month' ? `${MONTHS_LONG[p.month]} ${p.year}` : String(p.year)
}

export function previousPeriod(p: Period): Period {
  if (p.kind === 'year') return { kind: 'year', year: p.year - 1 }
  return p.month === 0 ? { kind: 'month', year: p.year - 1, month: 11 } : { kind: 'month', year: p.year, month: p.month - 1 }
}

export function nextPeriod(p: Period): Period {
  if (p.kind === 'year') return { kind: 'year', year: p.year + 1 }
  return p.month === 11 ? { kind: 'month', year: p.year + 1, month: 0 } : { kind: 'month', year: p.year, month: p.month + 1 }
}

/** The months (first days) a period covers. */
function monthsOf(p: Period): Date[] {
  return p.kind === 'month' ? [new Date(p.year, p.month, 1)] : Array.from({ length: 12 }, (_, m) => new Date(p.year, m, 1))
}

const startOfDay = (d: Date) => new Date(d.getFullYear(), d.getMonth(), d.getDate())

/** Days of the period up to and including today (all of them for a past period, none for a future one). */
function daysElapsed(p: Period, today: Date): number {
  const start = p.kind === 'month' ? new Date(p.year, p.month, 1) : new Date(p.year, 0, 1)
  const end = p.kind === 'month' ? new Date(p.year, p.month + 1, 0) : new Date(p.year, 11, 31)
  const last = startOfDay(today) < end ? startOfDay(today) : end
  if (last < start) return 0
  return Math.round((last.getTime() - start.getTime()) / 86_400_000) + 1
}

/** "30/09/2026" → Date, or null. */
function parseDay(cell: unknown): Date | null {
  const key = normaliseDateCell(cell)
  if (!key) return null
  return new Date(Number(key.slice(6)), Number(key.slice(3, 5)) - 1, Number(key.slice(0, 2)))
}

/** Older entries use the full card names; fold them into today's options. */
function paymentKey(payment: unknown): PaymentKey {
  if (typeof payment !== 'string' || !payment) return NOT_RECORDED
  if ((PAYMENT_METHODS as readonly string[]).includes(payment)) return payment as PaymentMethod
  if (/credit/i.test(payment)) return 'Credit Card'
  if (/debit/i.test(payment)) return 'Debit Card'
  return NOT_RECORDED
}

const entryAmount = (x: Record<string, unknown>) =>
  typeof x.amount === 'number' ? x.amount : (readNumber(x.amount as string) ?? 0)

/** Rows of the period's sheets of one kind, with their parsed day. */
function dayRows(book: Book, p: Period, kind: 'Expenses' | 'Study') {
  // Each row carries its sheet's column layout: sheets from before a category existed lack its column.
  const rows: { date: Date; row: (string | number | boolean)[]; layout: ExpenseLayout }[] = []
  for (const month of monthsOf(p)) {
    const data = book.read(sheetName(kind, month))
    const layout = expenseLayout(data)
    for (const row of data?.rows ?? []) {
      const date = parseDay(row[0])
      // Only rows that belong to this month: a stray row typed elsewhere never double-counts.
      if (date && date.getFullYear() === month.getFullYear() && date.getMonth() === month.getMonth()) rows.push({ date, row, layout })
    }
  }
  return rows
}

function emptyBuckets(p: Period, today: Date): Bucket[] {
  const t = startOfDay(today)
  if (p.kind === 'year') {
    return Array.from({ length: 12 }, (_, m) => {
      const first = new Date(p.year, m, 1)
      return { label: monthLabel(first).slice(0, 3), title: monthLabel(first), value: 0, future: first > t }
    })
  }
  const days = new Date(p.year, p.month + 1, 0).getDate()
  return Array.from({ length: days }, (_, i) => {
    const d = new Date(p.year, p.month, i + 1)
    const title = d.toLocaleDateString('en-IN', { weekday: 'short', day: 'numeric', month: 'short' })
    return { label: String(i + 1), title, value: 0, future: d > t }
  })
}

const bucketIndex = (p: Period, d: Date) => (p.kind === 'year' ? d.getMonth() : d.getDate() - 1)


/** A day row's total, without the Savings column when savings are left out. */
const rowTotal = (row: (string | number | boolean)[], layout: ExpenseLayout, includeSavings: boolean) =>
  sheetRowTotal(row, layout) - (includeSavings ? 0 : rowCategory(row, layout, 'Savings'))

function expenseTotal(book: Book, p: Period, includeSavings: boolean): number {
  return roundMoney(dayRows(book, p, 'Expenses').reduce((sum, { row, layout }) => sum + rowTotal(row, layout, includeSavings), 0))
}

function summarizeExpenses(book: Book, p: Period, today: Date, includeSavings: boolean): ExpenseSummary {
  const rows = dayRows(book, p, 'Expenses')
  const byCategory = new Map<Category, number>(CATEGORIES.map((c) => [c, 0]))
  const byPayment = new Map<PaymentKey, number>([...PAYMENT_METHODS, NOT_RECORDED].map((m) => [m as PaymentKey, 0]))
  const weekdayTotals = Array(7).fill(0) as number[]
  const overTime = emptyBuckets(p, today)
  const top: ExpenseSummary['top'] = []
  const dayTotals = new Map<string, { date: Date; value: number }>()
  let total = 0
  let entries = 0
  let unreadableDays = 0

  for (const { date, row, layout } of rows) {
    const dayTotal = rowTotal(row, layout, includeSavings)
    total += dayTotal
    CATEGORIES.forEach((c) => byCategory.set(c, byCategory.get(c)! + rowCategory(row, layout, c)))
    weekdayTotals[(date.getDay() + 6) % 7]! += dayTotal
    overTime[bucketIndex(p, date)]!.value += dayTotal
    const key = date.toDateString()
    dayTotals.set(key, { date, value: (dayTotals.get(key)?.value ?? 0) + dayTotal })

    const details = rowDetails(row, layout)
    if (!details.ok) {
      unreadableDays++
      continue
    }
    for (const x of details.items) {
      if (!isRecord(x) || x.removed === true) continue
      if (!includeSavings && x.category === 'Savings') continue
      const amount = entryAmount(x)
      entries++
      const method = paymentKey(x.payment)
      byPayment.set(method, byPayment.get(method)! + amount)
      top.push({
        item: (typeof x.item === 'string' && x.item.trim()) || (typeof x.category === 'string' ? x.category : ''),
        category: typeof x.category === 'string' ? x.category : '',
        amount,
        date: date.toLocaleDateString('en-IN', { day: 'numeric', month: 'short' }),
      })
    }
  }

  const elapsed = daysElapsed(p, today)
  // Average per weekday = that weekday's total ÷ how many of that weekday have passed in the period.
  const weekdayCounts = Array(7).fill(0) as number[]
  const start = p.kind === 'month' ? new Date(p.year, p.month, 1) : new Date(p.year, 0, 1)
  for (let i = 0; i < elapsed; i++) weekdayCounts[(new Date(start.getFullYear(), start.getMonth(), start.getDate() + i).getDay() + 6) % 7]!++

  let biggest: ExpenseSummary['biggest'] = null
  for (const { date, value } of dayTotals.values()) {
    if (value > 0 && (!biggest || value > biggest.value)) {
      biggest = { title: date.toLocaleDateString('en-IN', { weekday: 'short', day: 'numeric', month: 'short' }), value: roundMoney(value) }
    }
  }
  const saved = roundMoney(byCategory.get('Savings') ?? 0)
  const previous = previousPeriod(p)
  const hasPrevious = monthsOf(previous).some((m) => book.read(sheetName('Expenses', m)) !== null)

  return {
    total: roundMoney(total),
    spent: roundMoney(includeSavings ? total - saved : total),
    saved,
    previousTotal: hasPrevious ? expenseTotal(book, previous, includeSavings) : null,
    entries,
    activeDays: [...dayTotals.values()].filter((d) => d.value > 0).length,
    perDay: elapsed ? roundMoney(total / elapsed) : 0,
    biggest,
    byCategory: CATEGORIES.filter((c) => includeSavings || c !== 'Savings').map((category) => ({
      category,
      amount: roundMoney(byCategory.get(category)!),
    })),
    byPayment: [...byPayment].map(([method, amount]) => ({ method, amount: roundMoney(amount) })),
    byWeekday: WEEKDAYS.map((label, i) => ({ label, value: weekdayCounts[i] ? roundMoney(weekdayTotals[i]! / weekdayCounts[i]!) : 0 })),
    overTime: overTime.map((b) => ({ ...b, value: roundMoney(b.value) })),
    top: top.sort((a, b) => b.amount - a.amount).slice(0, 5),
    unreadableDays,
  }
}

function studyMinutes(book: Book, p: Period): number {
  return dayRows(book, p, 'Study').reduce((sum, { row }) => sum + (readNumber(row[1]) ?? 0), 0)
}

function summarizeStudy(book: Book, p: Period, today: Date): StudySummary {
  const rows = dayRows(book, p, 'Study')
  const overTime = emptyBuckets(p, today)
  const topics = new Map<string, { topic: string; minutes: number }>()
  const studiedDays = new Set<number>()
  let minutes = 0
  let sessions = 0

  for (const { date, row } of rows) {
    const m = readNumber(row[1]) ?? 0
    minutes += m
    overTime[bucketIndex(p, date)]!.value += m
    if (m > 0) studiedDays.add(startOfDay(date).getTime())
    const list = readJsonArray(row[2])
    if (!list.ok) continue
    for (const x of list.items) {
      if (!isRecord(x)) continue
      sessions++
      const name = typeof x.topic === 'string' ? x.topic.trim() : ''
      if (!name) continue
      // "react" and "React" are the same topic; keep the first spelling seen.
      const key = name.toLowerCase()
      const d = typeof x.duration === 'number' ? x.duration : (readNumber(x.duration as string) ?? 0)
      const t = topics.get(key) ?? { topic: name, minutes: 0 }
      t.minutes += d
      topics.set(key, t)
    }
  }

  let longest = 0
  let run = 0
  let prev = 0
  for (const day of [...studiedDays].sort((a, b) => a - b)) {
    run = prev && Math.round((day - prev) / 86_400_000) === 1 ? run + 1 : 1
    longest = Math.max(longest, run)
    prev = day
  }
  const previous = previousPeriod(p)
  const hasPrevious = monthsOf(previous).some((m) => book.read(sheetName('Study', m)) !== null)

  return {
    minutes,
    previousMinutes: hasPrevious ? studyMinutes(book, previous) : null,
    sessions,
    activeDays: studiedDays.size,
    perActiveDay: studiedDays.size ? Math.round(minutes / studiedDays.size) : 0,
    longestStreak: longest,
    overTime,
    topics: [...topics.values()].sort((a, b) => b.minutes - a.minutes),
  }
}

export function summarize(book: Book, period: Period, today = new Date()): Summary {
  return {
    period,
    label: periodLabel(period),
    previousLabel: periodLabel(previousPeriod(period)),
    expenses: summarizeExpenses(book, period, today, true),
    spending: summarizeExpenses(book, period, today, false),
    study: summarizeStudy(book, period, today),
    income: summarizeIncome(book, period),
    money: summarizeMoney(book, period, today),
  }
}

/** Uses the workbook copy already loaded by the other tabs; downloads only if OneDrive has a newer one. */
export async function loadSummary(period: Period, today = new Date()): Promise<Summary> {
  return summarize(await readBook(), period, today)
}
