import { beforeEach, describe, expect, it } from 'vitest'
import { createFakeGraph, type FakeGraph } from '../dev/fakeGraph'
import { base64ToSheets, sheetsToBase64, type Sheets } from '../dev/xlsxFixtures'
import { setAutopays } from './autopay'
import { setFileTarget } from './config'
import { addExpense } from './expenses'
import { configureGraph } from './graphClient'
import { addDeduction, addIncome, INCOME_HEADERS, incomeIn, loadIncome, removeDeduction, removeIncome } from './income'
import { loadSummary } from './summary'
import { forgetWorkbook } from './workbook'

let fake: FakeGraph
const sheets = () => base64ToSheets(fake.state.file!.base64)
function setup(initial: Sheets = {}) {
  forgetWorkbook()
  setFileTarget({ driveId: 'D1', itemId: 'fake-item' })
  fake = createFakeGraph({ file: { name: 'MyTracker.xlsx', eTag: '"{S},1"', base64: sheetsToBase64(initial) } })
  configureGraph({ getToken: async () => 't', fetcher: fake.fetch })
  setAutopays([])
}
const OCT8 = new Date(2026, 9, 8, 18, 0)

beforeEach(() => setup())

describe('extra income', () => {
  it('goes to its own Income sheet, newest first, and never touches spending', async () => {
    await addExpense({ id: 'e', amount: 200, category: 'Food', item: 'Lunch', payment: 'Cash' }, OCT8)
    await addIncome({ id: 'a', amount: 15000, source: 'Logo for Acme', via: 'Bank transfer', at: new Date(2026, 9, 2) })
    const list = await addIncome({ id: 'b', amount: 5000, source: 'Acme', via: 'UPI', at: OCT8 })
    expect(list.map((i) => [i.id, i.day, i.amount])).toEqual([
      ['b', '08/10/2026', 5000],
      ['a', '02/10/2026', 15000],
    ])
    expect(sheets()['Income']).toEqual([
      INCOME_HEADERS,
      ['a', '02/10/2026', 'Logo for Acme', 15000, 'Bank transfer', 0, 15000, '[]'],
      ['b', '08/10/2026', 'Acme', 5000, 'UPI', 0, 5000, '[]'],
    ])
    const summary = await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT8)
    expect(summary.spending.total).toBe(200)
    expect(summary.income).toMatchObject({ total: 20000, previousTotal: 0, count: 2 })
    expect(summary.income.bySource).toEqual([
      { source: 'Logo for Acme', amount: 15000 },
      { source: 'Acme', amount: 5000 },
    ])
  })

  it('is saved once even when retried, and can be removed', async () => {
    await addIncome({ id: 'a', amount: 100, source: 'Gig', via: 'Cash', at: OCT8 })
    await addIncome({ id: 'a', amount: 100, source: 'Gig', via: 'Cash', at: OCT8 })
    expect(await loadIncome()).toHaveLength(1)
    expect(await removeIncome('a')).toEqual([])
    expect(await removeIncome('a')).toEqual([])
  })

  it('by month and year, and a year summary adds up every month', async () => {
    await addIncome({ id: 'sep', amount: 3000, source: 'Gig', via: 'UPI', at: new Date(2026, 8, 30) })
    const list = await addIncome({ id: 'oct', amount: 2000, source: 'gig', via: 'UPI', at: OCT8 })
    expect(incomeIn(list, 2026, 8).map((i) => i.id)).toEqual(['sep'])
    expect(incomeIn(list, 2026).map((i) => i.id)).toEqual(['oct', 'sep'])
    const oct = await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT8)
    expect(oct.income).toMatchObject({ total: 2000, previousTotal: 3000 })
    const year = await loadSummary({ kind: 'year', year: 2026 }, OCT8)
    expect(year.income.total).toBe(5000)
    expect(year.income.bySource).toEqual([{ source: 'gig', amount: 5000 }]) // grouped regardless of case, named as most recently
  })

  it('with no income recorded, the summary says so', async () => {
    const s = await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT8)
    expect(s.income).toEqual({ total: 0, received: 0, deducted: 0, previousTotal: null, count: 0, bySource: [] })
  })

  it('deduct: passed on to someone, only what is kept counts as income, and never as spending', async () => {
    await addExpense({ id: 'e', amount: 200, category: 'Food', item: 'Lunch', payment: 'Cash' }, OCT8)
    let list = await addIncome({ id: 'a', amount: 12000, source: 'Project', via: 'UPI', at: OCT8, deduction: { id: 'd1', to: 'Manoj', amount: 9000 } })
    expect(list[0]).toMatchObject({ amount: 12000, deducted: 9000, kept: 3000 })
    expect(sheets()['Income']![1]!.slice(5, 7)).toEqual([9000, 3000])

    await addDeduction('a', { id: 'd2', to: 'Chetan', amount: 1000, at: new Date(2026, 9, 9) })
    list = await addDeduction('a', { id: 'd2', to: 'Chetan', amount: 1000 }) // a retry adds nothing
    expect(list[0]).toMatchObject({ deducted: 10000, kept: 2000 })
    expect(list[0]!.deductions.map((d) => [d.to, d.amount, d.day])).toEqual([
      ['Manoj', 9000, '08/10/2026'],
      ['Chetan', 1000, '09/10/2026'],
    ])
    await expect(addDeduction('a', { id: 'd3', to: 'X', amount: 2500 })).rejects.toMatchObject({ kind: 'data' })

    const s = await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT8)
    expect(s.income).toMatchObject({ total: 2000, received: 12000, deducted: 10000 })
    expect(s.spending.total).toBe(200)

    list = await removeDeduction('a', 'd1')
    expect(list[0]).toMatchObject({ deducted: 1000, kept: 11000 })
  })

  it('an Income sheet from before deductions gains the columns on the next change', async () => {
    setup({ Income: [['ID', 'Date', 'From', 'Amount', 'Received via'], ['old', '01/10/2026', 'Gig', 5000, 'UPI']] })
    expect((await loadIncome())[0]).toMatchObject({ amount: 5000, kept: 5000, deductions: [] })
    await addDeduction('old', { id: 'd', to: 'Riya', amount: 2000 }, OCT8)
    const rows = sheets()['Income']!
    expect(rows[0]).toEqual(INCOME_HEADERS)
    expect(rows[1]!.slice(0, 7)).toEqual(['old', '01/10/2026', 'Gig', 5000, 'UPI', 2000, 3000])
  })

  it('more than received is refused when adding', async () => {
    await expect(addIncome({ id: 'a', amount: 100, source: 'x', via: 'UPI', at: OCT8, deduction: { id: 'd', to: 'y', amount: 101 } })).rejects.toMatchObject({ kind: 'data' })
  })
})
