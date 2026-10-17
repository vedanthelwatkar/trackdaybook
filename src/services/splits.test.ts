import { beforeEach, describe, expect, it } from 'vitest'
import { createFakeGraph, type FakeGraph } from '../dev/fakeGraph'
import { base64ToSheets, sheetsToBase64, type Sheets } from '../dev/xlsxFixtures'
import { setFileTarget } from './config'
import { addExpense, EXPENSE_HEADERS, equalShare, loadExpenses, loadOwed, setRepaid, updateExpense } from './expenses'
import { configureGraph } from './graphClient'
import { setAutopays } from './autopay'
import { loadSummary } from './summary'
import { forgetWorkbook } from './workbook'
import { planSplit, type SplitDraft } from '../lib/split'

let fake: FakeGraph
const sheets = () => base64ToSheets(fake.state.file!.base64)
function setup(initial: Sheets = {}) {
  forgetWorkbook()
  setFileTarget({ driveId: 'D1', itemId: 'fake-item' })
  fake = createFakeGraph({ file: { name: 'MyTracker.xlsx', eTag: '"{S},1"', base64: sheetsToBase64(initial) } })
  configureGraph({ getToken: async () => 't', fetcher: fake.fetch })
  setAutopays([])
}

const OCT = 'Oct 2026 - Expenses'
const SEP = 'Sep 2026 - Expenses'
const OCT8 = (h = 20) => new Date(2026, 9, 8, h, 0)
const FOOD = EXPENSE_HEADERS.indexOf('Food')
const TOTAL = EXPENSE_HEADERS.indexOf('Total')
const DETAILS = EXPENSE_HEADERS.indexOf('Details')
const friends = ['Manoj', 'Chetan', 'Harshada'].map((name) => ({ name }))
const dinner = (extra: object = {}) => ({ id: 'd', amount: 4000, category: 'Food' as const, item: 'Dinner', payment: 'UPI' as const, split: friends, ...extra })

beforeEach(() => setup())

describe('split expenses', () => {
  it('counts all you paid until people pay you back, keeping each share in Details', async () => {
    const s = await addExpense(dinner(), OCT8())
    expect(s.todayTotal).toBe(4000)
    expect(s.entries[0]).toMatchObject({ amount: 4000, fullAmount: 4000, split: friends.map((f) => ({ ...f, share: 1000, repaid: false })) })
    const row = sheets()[OCT]![1]!
    expect([row[FOOD], row[TOTAL]]).toEqual([4000, 4000])
    expect(JSON.parse(row[DETAILS] as string)[0]).toMatchObject({ amount: 4000, fullAmount: 4000 })
  })

  it('ticking someone takes their share off your spending; unticking puts it back', async () => {
    await addExpense({ id: 'tea', amount: 30, category: 'Food', item: 'Tea', payment: 'Cash' }, OCT8(9))
    await addExpense(dinner(), OCT8())
    const after = await setRepaid({ id: 'd', day: '08/10/2026', name: 'Chetan', repaid: true })
    expect(after).toMatchObject({ amount: 3000, fullAmount: 4000 })
    expect(after.split.find((p) => p.name === 'Chetan')!.repaid).toBe(true)
    let row = sheets()[OCT]![1]!
    expect([row[FOOD], row[TOTAL]]).toEqual([3030, 3030])

    await setRepaid({ id: 'd', day: '08/10/2026', name: 'Manoj', repaid: true })
    await setRepaid({ id: 'd', day: '08/10/2026', name: 'Manoj', repaid: true }) // a retry changes nothing
    expect((await loadExpenses(OCT8())).todayTotal).toBe(2030)

    await setRepaid({ id: 'd', day: '08/10/2026', name: 'Chetan', repaid: false })
    row = sheets()[OCT]![1]!
    expect([row[FOOD], row[TOTAL]]).toEqual([3030, 3030])
    const summary = await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT8())
    expect(summary.spending.total).toBe(3030)
  })

  it('everyone paid back: only your share is left, and it is no longer owed', async () => {
    await addExpense(dinner(), OCT8())
    for (const f of friends) await setRepaid({ id: 'd', day: '08/10/2026', name: f.name, repaid: true })
    expect((await loadExpenses(OCT8())).todayTotal).toBe(1000)
    expect(await loadOwed()).toEqual([])
  })

  it('lists what is still owed across months, newest first', async () => {
    await addExpense({ ...dinner(), id: 'old', item: 'Movie', amount: 900, split: [{ name: 'Manoj' }, { name: 'Chetan' }] }, new Date(2026, 8, 20, 19))
    await addExpense(dinner(), OCT8())
    await addExpense({ id: 'x', amount: 50, category: 'Food', item: 'Solo', payment: 'Cash' }, OCT8())
    const owed = await loadOwed()
    expect(owed.map((o) => [o.item, o.day])).toEqual([
      ['Dinner', '08/10/2026'],
      ['Movie', '20/09/2026'],
    ])
    expect(owed[1]!.split.map((p) => p.share)).toEqual([300, 300])
    expect(Object.keys(sheets())).toContain(SEP)
  })

  it('an uneven amount: each share rounds down, you cover the paisa left over', async () => {
    expect(equalShare(1000, 2)).toBe(333.33)
    const s = await addExpense({ ...dinner(), amount: 1000, split: [{ name: 'A' }, { name: 'B' }] }, OCT8())
    expect(s.entries[0]!.split!.map((p) => p.share)).toEqual([333.33, 333.33])
  })

  it('names are tidied: blanks and repeats dropped', async () => {
    const s = await addExpense({ ...dinner(), split: [{ name: ' Manoj ' }, { name: 'manoj' }, { name: '' }, { name: 'Chetan' }] }, OCT8())
    expect(s.entries[0]!.split!.map((p) => [p.name, p.share])).toEqual([
      ['Manoj', 1333.33],
      ['Chetan', 1333.33],
    ])
  })

  it('editing keeps who has paid back, and recomputes the shares', async () => {
    await addExpense(dinner(), OCT8())
    await setRepaid({ id: 'd', day: '08/10/2026', name: 'Manoj', repaid: true })
    const s = await updateExpense(
      { ...dinner({ amount: 5000, split: [{ name: 'Manoj', repaid: true }, { name: 'Chetan' }, { name: 'Harshada' }, { name: 'Riya' }] }), originalId: 'd', originalDay: OCT8() },
      OCT8(),
    )
    expect(s.entries).toHaveLength(1)
    expect(s.entries[0]).toMatchObject({ amount: 4000, fullAmount: 5000 })
    expect(s.todayTotal).toBe(4000)
  })

  it('a split expense that was deleted cannot be ticked', async () => {
    await expect(setRepaid({ id: 'gone', day: '08/10/2026', name: 'Manoj', repaid: true })).rejects.toMatchObject({ kind: 'data' })
  })

  it('by amount: each person has their own share, yours is the rest', async () => {
    const s = await addExpense({ ...dinner(), split: [{ name: 'Manoj', share: 1500 }, { name: 'Chetan', share: 500 }, { name: 'Harshada', share: 1200 }] }, OCT8())
    expect(s.entries[0]!.split!.map((p) => [p.name, p.share])).toEqual([
      ['Manoj', 1500],
      ['Chetan', 500],
      ['Harshada', 1200],
    ])
    expect(s.todayTotal).toBe(4000)
    await setRepaid({ id: 'd', day: '08/10/2026', name: 'Manoj', repaid: true })
    expect((await loadExpenses(OCT8())).todayTotal).toBe(2500)
  })

  it('refuses shares that add up to more than the amount', async () => {
    await expect(addExpense({ ...dinner(), amount: 1000, split: [{ name: 'A', share: 800 }, { name: 'B', share: 300 }] }, OCT8())).rejects.toMatchObject({ kind: 'data' })
  })
})

describe('the split form', () => {
  const draft = (d: Partial<SplitDraft>): SplitDraft => ({ on: true, equal: true, people: [], pending: '', mine: '', ...d })
  const p = (name: string, share?: string) => ({ name, repaid: false, ...(share === undefined ? {} : { share }) })

  it('equally: everyone including you, and the name being typed', () => {
    expect(planSplit(draft({ people: [p('Manoj'), p('Chetan')], pending: 'Harshada' }), 4000)).toMatchObject({ issue: null, each: 1000, mine: 1000, back: 3000 })
  })

  it('by amount: your share is what is left unless you type it', () => {
    const people = [p('Manoj', '1,500'), p('Chetan', '500')]
    expect(planSplit(draft({ equal: false, people }), 4000)).toMatchObject({ issue: null, mine: 2000, back: 2000 })
    expect(planSplit(draft({ equal: false, people, mine: '2,000' }), 4000).issue).toBeNull()
    expect(planSplit(draft({ equal: false, people, mine: '1,000' }), 4000).issue).toBe('The shares add up to ₹3,000, not ₹4,000.')
    expect(planSplit(draft({ equal: false, people: [p('Manoj', '5,000')] }), 4000).issue).toMatch(/more than ₹4,000/)
    expect(planSplit(draft({ equal: false, people: [p('Manoj', '')] }), 4000).issue).toBe('Enter Manoj’s share.')
    expect(planSplit(draft({ equal: false, people, pending: 'Riya' }), 4000).issue).toBe('Tap Add to include Riya.')
    expect(planSplit(draft({ equal: false, people: [p('Manoj', '4,000')], mine: '0' }), 4000)).toMatchObject({ issue: null, mine: 0 })
  })

  it('not split: nothing to save, nothing in the way', () => {
    expect(planSplit(draft({ on: false, people: [p('Manoj')] }), 4000)).toMatchObject({ people: [], issue: null })
  })
})

describe('paid back on', () => {
  it('ticking stores the day they paid you back; unticking clears it; editing keeps it', async () => {
    await addExpense(dinner(), OCT8())
    const after = await setRepaid({ id: 'd', day: '08/10/2026', name: 'Chetan', repaid: true }, new Date(2026, 9, 12, 9))
    expect(after.split.find((p) => p.name === 'Chetan')).toMatchObject({ repaid: true, repaidOn: '12/10/2026' })
    expect(JSON.parse(sheets()[OCT]![1]![DETAILS] as string)[0].split[1]).toEqual({ name: 'Chetan', share: 1000, repaid: true, repaidOn: '12/10/2026' })

    // A second tick on another day doesn't move the date.
    await setRepaid({ id: 'd', day: '08/10/2026', name: 'Chetan', repaid: true }, new Date(2026, 9, 14))
    expect((await loadExpenses(OCT8())).entries[0]!.split![1]!.repaidOn).toBe('12/10/2026')

    const s = await updateExpense(
      { ...dinner({ item: 'Team dinner', split: [{ name: 'Manoj' }, { name: 'Chetan', repaid: true, repaidOn: '12/10/2026' }, { name: 'Harshada' }] }), originalId: 'd', originalDay: OCT8() },
      OCT8(),
    )
    expect(s.entries[0]!.split![1]).toMatchObject({ repaid: true, repaidOn: '12/10/2026' })

    const undone = await setRepaid({ id: 'd', day: '08/10/2026', name: 'Chetan', repaid: false })
    expect(undone.split[1]).toEqual({ name: 'Chetan', share: 1000, repaid: false })
  })
})
