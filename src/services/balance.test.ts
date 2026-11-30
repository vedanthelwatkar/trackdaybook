import { beforeEach, describe, expect, it } from 'vitest'
import { createFakeGraph, type FakeGraph } from '../dev/fakeGraph'
import { base64ToSheets, sheetsToBase64 } from '../dev/xlsxFixtures'
import { setAutopays } from './autopay'
import { BALANCE_HEADERS, balanceIn, balanceMonthFor, isLastDayOfMonth, loadBalances, removeBalance, setBalance } from './balance'
import { setFileTarget } from './config'
import { addExpense } from './expenses'
import { configureGraph } from './graphClient'
import { addIncome } from './income'
import { loadSummary } from './summary'
import { forgetWorkbook } from './workbook'

let fake: FakeGraph
const sheets = () => base64ToSheets(fake.state.file!.base64)

beforeEach(() => {
  forgetWorkbook()
  setFileTarget({ driveId: 'D1', itemId: 'fake-item' })
  fake = createFakeGraph({ file: { name: 'MyTracker.xlsx', eTag: '"{S},1"', base64: sheetsToBase64({}) } })
  configureGraph({ getToken: async () => 't', fetcher: fake.fetch })
  setAutopays([])
})

describe('month balance', () => {
  it('knows the last day of each month', () => {
    expect(isLastDayOfMonth(new Date(2026, 10, 30))).toBe(true) // 30 Nov
    expect(isLastDayOfMonth(new Date(2026, 11, 30))).toBe(false) // 30 Dec
    expect(isLastDayOfMonth(new Date(2026, 11, 31))).toBe(true)
    expect(isLastDayOfMonth(new Date(2027, 1, 28))).toBe(true)
    expect(isLastDayOfMonth(new Date(2028, 1, 28))).toBe(false) // leap year
    expect(isLastDayOfMonth(new Date(2028, 1, 29))).toBe(true)
  })

  it('on the last day it is for next month, otherwise for this one', () => {
    expect(balanceMonthFor(new Date(2026, 10, 30, 20))).toEqual(new Date(2026, 11, 1))
    expect(balanceMonthFor(new Date(2026, 11, 31))).toEqual(new Date(2027, 0, 1))
    expect(balanceMonthFor(new Date(2026, 11, 2))).toEqual(new Date(2026, 11, 1))
  })

  it('is saved to the Balance sheet, one row per month, replaced when changed', async () => {
    const nov30 = new Date(2026, 10, 30, 19)
    await setBalance({ month: new Date(2026, 11, 1), salary: 80000, carried: 12500.5 }, nov30)
    let list = await setBalance({ month: new Date(2026, 10, 1), salary: 80000, carried: 0 }, nov30)
    expect(balanceIn(list, new Date(2026, 11, 15))).toEqual({ month: 'Dec 2026', salary: 80000, carried: 12500.5, start: 92500.5, recordedOn: '30/11/2026' })

    list = await setBalance({ month: new Date(2026, 11, 1), salary: 80000, carried: 10000 }, new Date(2026, 11, 1))
    expect(balanceIn(list, new Date(2026, 11, 1))?.start).toBe(90000)
    expect(sheets()['Balance']).toEqual([
      BALANCE_HEADERS,
      ['Dec 2026', 80000, 10000, 90000, '01/12/2026'],
      ['Nov 2026', 80000, 0, 80000, '30/11/2026'],
    ])

    expect(await removeBalance(new Date(2026, 11, 1))).toHaveLength(1)
    expect((await loadBalances()).map((b) => b.month)).toEqual(['Nov 2026'])
  })
  it('in the summary: had = balance + extra income; left is the next bank balance once typed, else an estimate', async () => {
    await setBalance({ month: new Date(2026, 11, 1), salary: 80000, carried: 20000 }, new Date(2026, 10, 30))
    await addIncome({ id: 'f', amount: 10000, source: 'Gig', via: 'UPI', at: new Date(2026, 11, 3), deduction: { id: 'd', to: 'A', amount: 2000 } })
    await addExpense({ id: 'a', amount: 30000, category: 'Shopping', item: 'Phone', payment: 'UPI', upiApp: 'GPay' }, new Date(2026, 11, 4, 10))
    await addExpense({ id: 'b', amount: 70, category: 'Savings', item: 'Jar', payment: 'UPI', upiApp: 'GPay' }, new Date(2026, 11, 4, 11))

    const dec10 = new Date(2026, 11, 10)
    let [m] = (await loadSummary({ kind: 'month', year: 2026, month: 11 }, dec10)).money.months
    expect(m).toMatchObject({ start: 100000, extra: 8000, had: 108000, spent: 30070, left: 77930, leftIs: 'estimate', unlogged: 0, daysLeft: 22 })

    // 31 Dec: salary in, the bank shows ₹77,000 before it: ₹930 went unlogged.
    await setBalance({ month: new Date(2027, 0, 1), salary: 80000, carried: 77000 }, new Date(2026, 11, 31))
    ;[m] = (await loadSummary({ kind: 'month', year: 2026, month: 11 }, new Date(2027, 0, 2))).money.months
    expect(m).toMatchObject({ left: 77000, leftIs: 'actual', unlogged: 930, daysLeft: 0 })

    const year = await loadSummary({ kind: 'year', year: 2026 }, new Date(2027, 0, 2))
    expect(year.money.months.map((x) => x.month)).toEqual(['Dec 2026'])
    expect((await loadSummary({ kind: 'month', year: 2026, month: 10 }, dec10)).money.months).toEqual([])
  })
})
