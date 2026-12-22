import { beforeEach, describe, expect, it } from 'vitest'
import { createFakeGraph, type FakeGraph } from '../dev/fakeGraph'
import { base64ToSheets, sheetsToBase64, type Sheets } from '../dev/xlsxFixtures'
import { setAutopays } from './autopay'
import { BUDGET_HEADERS, loadBudget, setBudget } from './budget'
import { setFileTarget } from './config'
import { addExpense, type Category } from './expenses'
import { configureGraph } from './graphClient'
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
const NOV = new Date(2026, 10, 15, 12)
const DEC = new Date(2026, 11, 22, 12)
const JAN = new Date(2027, 0, 3, 12)
const spend = (id: string, amount: number, category: Category, at: Date) => addExpense({ id, amount, category, item: id, payment: 'Cash', at }, at)

beforeEach(() => setup())

describe('monthly budget', () => {
  it('counts day-to-day spending of that month only, not savings or subscriptions', async () => {
    await spend('lunch', 250.5, 'Food', DEC)
    await spend('sip', 5000, 'Savings', DEC)
    await spend('claude', 1999, 'Subscriptions', DEC)
    await spend('old', 900, 'Food', NOV)
    expect(await loadBudget(DEC)).toEqual({ budget: null, used: 250.5, left: null })
    expect(await setBudget(20000, DEC)).toEqual({ budget: 20000, used: 250.5, left: 19749.5 })
  })

  it('holds from its month on, and changing it leaves earlier months alone', async () => {
    await setBudget(20000, DEC)
    expect((await loadBudget(NOV)).budget).toBeNull()
    expect((await loadBudget(JAN)).budget).toBe(20000)
    await setBudget(25000, JAN)
    expect((await loadBudget(DEC)).budget).toBe(20000)
    expect(sheets()['Budget']).toEqual([BUDGET_HEADERS, ['01/12/2026', 20000], ['01/01/2027', 25000]])
  })

  it('changing it again in the same month replaces that row', async () => {
    await setBudget(20000, DEC)
    await setBudget(18000, DEC)
    expect(sheets()['Budget']).toEqual([BUDGET_HEADERS, ['01/12/2026', 18000]])
  })

  it('going over shows as a negative amount left', async () => {
    await setBudget(1000, DEC)
    await spend('shoes', 1500, 'Shopping', DEC)
    expect(await loadBudget(DEC)).toEqual({ budget: 1000, used: 1500, left: -500 })
  })

  it('removing it stops it from that month, and earlier months keep theirs', async () => {
    await setBudget(20000, DEC)
    expect((await setBudget(null, JAN)).budget).toBeNull()
    expect((await loadBudget(DEC)).budget).toBe(20000)
  })

  it('reads rows typed in Excel: any day of the month, a date cell, rows out of order', async () => {
    setup({ Budget: [BUDGET_HEADERS, ['15/01/2027', 25000], [46357, '20,000'], ['', ''], ['note', 5]] }) // 46357 = 01/12/2026
    expect((await loadBudget(DEC)).budget).toBe(20000)
    expect((await loadBudget(JAN)).budget).toBe(25000)
  })
})
