import { beforeEach, describe, expect, it } from 'vitest'
import { createFakeGraph, type FakeGraph } from '../dev/fakeGraph'
import { base64ToSheets, sheetsToBase64, type Sheets } from '../dev/xlsxFixtures'
import { setAutopays } from './autopay'
import { setFileTarget } from './config'
import { addExpense } from './expenses'
import { configureGraph } from './graphClient'
import { addIncome, INCOME_HEADERS, incomeIn, loadIncome, removeIncome } from './income'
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
    expect(sheets()['Income']).toEqual([INCOME_HEADERS, ['a', '02/10/2026', 'Logo for Acme', 15000, 'Bank transfer'], ['b', '08/10/2026', 'Acme', 5000, 'UPI']])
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
    expect(s.income).toEqual({ total: 0, previousTotal: null, count: 0, bySource: [] })
  })
})
