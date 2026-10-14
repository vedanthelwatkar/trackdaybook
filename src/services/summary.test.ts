import { beforeEach, describe, expect, it } from 'vitest'
import { createFakeGraph, type FakeGraph } from '../dev/fakeGraph'
import { sheetsToBase64, type Sheets } from '../dev/xlsxFixtures'
import { setFileTarget } from './config'
import { EXPENSE_HEADERS } from './expenses'
import { configureGraph } from './graphClient'
import { STUDY_HEADERS } from './study'
import { loadSummary } from './summary'
import { forgetWorkbook } from './workbook'

let fake: FakeGraph
function setup(initial: Sheets) {
  forgetWorkbook()
  setFileTarget({ driveId: 'D1', itemId: 'fake-item' })
  fake = createFakeGraph({ file: { name: 'MyTracker.xlsx', eTag: '"{S},1"', base64: sheetsToBase64(initial) } })
  configureGraph({ getToken: async () => 't', fetcher: fake.fetch })
}

// Date, Food, Vehicle, Savings, Quick Commerce, Shopping, Travelling, Utilities, Subscriptions, Health, Casual, Other, Total, Details
const day = (date: string, cats: Partial<Record<number, number>>, details: unknown[] = []) => {
  const values = Array.from({ length: 11 }, (_, i) => cats[i] ?? 0)
  return [date, ...values, values.reduce((a, b) => a + b, 0), JSON.stringify(details)]
}
const e = (item: string, amount: number, category: string, payment?: string) => ({ id: item, item, amount, category, payment, time: '10:00' })

const OCT3 = new Date(2026, 9, 3, 15, 0)

beforeEach(() =>
  setup({
    'Sep 2026 - Expenses': [EXPENSE_HEADERS, day('30/09/2026', { 0: 405, 2: 70 }, [e('Coffee', 405, 'Food', 'Mastercard Credit Card'), e('Jar', 70, 'Savings', 'UPI')])],
    'Oct 2026 - Expenses': [
      EXPENSE_HEADERS,
      day('01/10/2026', { 2: 70, 5: 64.25 }, [e('Jar', 70, 'Savings', 'UPI'), e('Train', 64.25, 'Travelling', 'UPI')]),
      day('02/10/2026', { 0: 501, 2: 70 }, [e('Jar', 70, 'Savings', 'UPI'), e('Starbucks', 321, 'Food', 'Credit Card'), e('Waffle', 180, 'Food')]),
      day('03/10/2026', { 0: 450, 2: 30070 }, [e('Jar', 70, 'Savings', 'UPI'), e('SIP', 30000, 'Savings', 'Debit Card'), e('Mcd', 450, 'Food', 'Cash')]),
    ],
    'Oct 2026 - Study': [
      STUDY_HEADERS,
      ['01/10/2026', 90, JSON.stringify([{ topic: 'React', duration: 60 }, { topic: 'AWS', duration: 30 }])],
      ['02/10/2026', 45, JSON.stringify([{ topic: 'react', duration: 45 }])],
    ],
    'Notes': [['Anything else in the workbook is ignored']],
  }),
)

describe('month summary', () => {
  it('totals, savings split out, comparison with the previous month', async () => {
    const s = await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT3)
    expect(s.label).toBe('October 2026')
    expect(s.previousLabel).toBe('September 2026')
    const x = s.expenses
    expect(x).toMatchObject({ total: 31225.25, saved: 30210, spent: 1015.25, previousTotal: 475, entries: 8, activeDays: 3 })
    expect(x.perDay).toBe(roundTo(31225.25 / 3)) // three days of October have passed
    expect(x.biggest).toMatchObject({ value: 30520 })
    expect(x.byCategory.find((c) => c.category === 'Food')!.amount).toBe(951)
    expect(x.byCategory.map((c) => c.category)).toEqual(['Food', 'Vehicle', 'Savings', 'Quick Commerce', 'Shopping', 'Travelling', 'Utilities', 'Subscriptions', 'Health', 'Casual', 'Other'])
  })

  it('the spending view leaves savings out everywhere', async () => {
    const { spending } = await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT3)
    expect(spending).toMatchObject({ total: 1015.25, spent: 1015.25, saved: 30210, previousTotal: 405, entries: 4 })
    expect(spending.byCategory.map((c) => c.category)).not.toContain('Savings')
    expect(spending.overTime[2]!.value).toBe(450)
    expect(spending.top.map((t) => t.item)).toEqual(['Mcd', 'Starbucks', 'Waffle', 'Train'])
    expect(spending.byPayment.find((p) => p.method === 'UPI')!.amount).toBe(64.25)
  })

  it('buckets every day of the month, marking the days still to come', async () => {
    const { expenses } = await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT3)
    expect(expenses.overTime).toHaveLength(31)
    expect(expenses.overTime.slice(0, 4).map((b) => [b.label, b.value, b.future])).toEqual([
      ['1', 134.25, false],
      ['2', 571, false],
      ['3', 30520, false],
      ['4', 0, true],
    ])
  })

  it('groups payments, folding the old card names into Credit Card', async () => {
    const { expenses } = await loadSummary({ kind: 'month', year: 2026, month: 8 }, OCT3)
    expect(expenses.byPayment).toEqual([
      { method: 'Credit Card', amount: 405 },
      { method: 'Debit Card', amount: 0 },
      { method: 'UPI', amount: 70 },
      { method: 'Cash', amount: 0 },
      { method: 'Not recorded', amount: 0 },
    ])
    const oct = await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT3)
    expect(oct.expenses.byPayment.find((p) => p.method === 'Not recorded')!.amount).toBe(180) // the Waffle
    expect(oct.expenses.top.map((t) => t.item)).toEqual(['SIP', 'Mcd', 'Starbucks', 'Waffle', 'Jar'])
  })

  it('study: total, sessions, topics merged regardless of case, streak', async () => {
    const { study } = await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT3)
    expect(study).toMatchObject({ minutes: 135, sessions: 3, activeDays: 2, perActiveDay: 68, longestStreak: 2, previousMinutes: null })
    expect(study.topics).toEqual([
      { topic: 'React', minutes: 105 },
      { topic: 'AWS', minutes: 30 },
    ])
  })

  it('a month with no sheet is simply empty', async () => {
    const s = await loadSummary({ kind: 'month', year: 2026, month: 6 }, OCT3)
    expect(s.expenses).toMatchObject({ total: 0, entries: 0, biggest: null, previousTotal: null })
    expect(s.study.minutes).toBe(0)
  })
})

describe('year summary', () => {
  it('one bucket per month, months still to come marked', async () => {
    const s = await loadSummary({ kind: 'year', year: 2026 }, OCT3)
    expect(s.label).toBe('2026')
    expect(s.expenses.total).toBe(31700.25)
    expect(s.expenses.previousTotal).toBeNull()
    const b = s.expenses.overTime
    expect(b.map((x) => x.label)).toEqual(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'])
    expect([b[8]!.value, b[9]!.value, b[10]!.future]).toEqual([475, 31225.25, true])
  })

  it('reads the workbook once: no extra download for the summary', async () => {
    await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT3)
    await loadSummary({ kind: 'year', year: 2026 }, OCT3)
    expect(fake.calls.filter((c) => c === 'GET download')).toHaveLength(1)
  })
})

function roundTo(n: number) {
  return Math.round(n * 100) / 100
}
