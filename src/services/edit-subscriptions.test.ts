import * as XLSX from 'xlsx'
import { beforeEach, describe, expect, it } from 'vitest'
import { createFakeGraph, toBase64, type FakeGraph } from '../dev/fakeGraph'
import { base64ToSheets, sheetsToBase64, type Sheets } from '../dev/xlsxFixtures'
import { setFileTarget } from './config'
import { addExpense, deleteExpense, EXPENSE_HEADERS, loadExpenses, updateExpense } from './expenses'
import { configureGraph } from './graphClient'
import { applyAutopays, setAutopays } from './autopay'
import { addSession } from './study'
import { addSubscription, loadSubscriptions, nextCharge, removeSubscription } from './subscriptions'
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
const puts = () => fake.calls.filter((c) => c === 'PUT content').length

const OCT = 'Oct 2026 - Expenses'
const SEP = 'Sep 2026 - Expenses'
const OCT8 = (h = 12, m = 0) => new Date(2026, 9, 8, h, m)
// The layout every sheet had before Subscriptions existed.
const LEGACY = ['Date', 'Food', 'Vehicle', 'Savings', 'Quick Commerce', 'Shopping', 'Travelling', 'Utilities', 'Other', 'Total', 'Details']
const legacyRow = (date: string, food: number, other: number, details: unknown[]) => [date, food, 0, 0, 0, 0, 0, 0, other, food + other, JSON.stringify(details)]

beforeEach(() => setup())

describe('sheets from before the Subscriptions category', () => {
  const tea = { id: 't', item: 'Tea', amount: 20, category: 'Food', time: '09:00' }
  const gift = { id: 'g', item: 'Gift', amount: 500, category: 'Other', time: '10:00' }

  it('read as before, by header name', async () => {
    setup({ [OCT]: [LEGACY, legacyRow('08/10/2026', 20, 500, [tea, gift])] })
    const s = await loadExpenses(OCT8())
    expect(s).toMatchObject({ todayTotal: 520, monthTotal: 520 })
    expect(s.entries.map((e) => e.item)).toEqual(['Tea', 'Gift'])
    const sum = await loadSummary({ kind: 'month', year: 2026, month: 9 }, OCT8())
    expect(sum.expenses.byCategory.find((c) => c.category === 'Other')!.amount).toBe(500)
    expect(sum.expenses.byCategory.find((c) => c.category === 'Subscriptions')!.amount).toBe(0)
    expect(puts()).toBe(0) // reading never writes
  })

  it('gain the column before Other on the first write, everything else moving along intact', async () => {
    setup({ [OCT]: [LEGACY, legacyRow('07/10/2026', 20, 500, [tea, gift])] })
    await addExpense({ id: 'n', amount: 199, category: 'Subscriptions', item: 'Netflix', payment: 'UPI', upiApp: 'GPay' }, OCT8())
    const rows = sheets()[OCT]!
    expect(rows[0]).toEqual(EXPENSE_HEADERS)
    expect(rows[1]!.slice(0, 13)).toEqual(['07/10/2026', 20, 0, 0, 0, 0, 0, 0, 0, 0, 0, 500, 520]) // blank Subscriptions reads as 0
    expect(JSON.parse(rows[1]![13] as string)).toEqual([tea, gift])
    expect(rows[2]!.slice(0, 13)).toEqual(['08/10/2026', 0, 0, 0, 0, 0, 0, 0, 199, 0, 0, 0, 199])
  })

  it('moves column widths with their columns (Details stays wide)', async () => {
    const ws = XLSX.utils.aoa_to_sheet([LEGACY, legacyRow('07/10/2026', 20, 0, [tea])])
    ws['!cols'] = LEGACY.map((_, i) => ({ wch: i === 10 ? 200 : 10 }))
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, OCT)
    fake.replaceContent(toBase64(XLSX.write(wb, { type: 'array', bookType: 'xlsx', cellStyles: true }) as ArrayBuffer))
    await addExpense({ id: 'x', amount: 5, category: 'Food', item: 'x', payment: 'Cash' }, OCT8())
    const after = XLSX.read(fake.state.file!.base64, { type: 'base64', cellStyles: true }).Sheets[OCT]!
    const widths = (after['!cols'] ?? []).map((c) => Math.round(c?.wch ?? c?.width ?? 0))
    expect(widths[13]).toBeGreaterThan(100) // Details, now column N
    expect(widths[12]).toBeLessThan(20) // Total
  })

  it('on a sheet with formulas, get the column at the end instead, so no formula breaks', async () => {
    const ws = XLSX.utils.aoa_to_sheet([LEGACY, legacyRow('07/10/2026', 20, 0, [tea]), ['Month', '', '', '', '', '', '', '', '', 0, '']])
    ws.J3 = { t: 'n', v: 20, f: 'SUM(J2:J2)' }
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, OCT)
    fake.replaceContent(toBase64(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer))
    await addExpense({ id: 'n', amount: 199, category: 'Subscriptions', item: 'Netflix', payment: 'UPI' }, OCT8())
    const out = XLSX.read(fake.state.file!.base64, { type: 'base64' }).Sheets[OCT]!
    expect(out.J3?.f).toBe('SUM(J2:J2)') // untouched
    expect(out.L1?.v).toBe('Subscriptions')
    const s = await loadExpenses(OCT8())
    expect(s.todayTotal).toBe(199)
  })
})

describe('editing an expense', () => {
  const base = { amount: 300, category: 'Food' as const, item: 'Lunch', payment: 'UPI' as const, upiApp: 'GPay' as const }

  it('same day: replaces the entry and moves its amount between categories', async () => {
    await addExpense({ ...base, id: 'a', at: OCT8(13) }, OCT8())
    await addExpense({ ...base, id: 'b', amount: 50, item: 'Tea', at: OCT8(16) }, OCT8())
    const s = await updateExpense(
      { ...base, id: 'a', originalId: 'a', originalDay: OCT8(), amount: 450, category: 'Shopping', item: 'Shirt', payment: 'Cash', at: OCT8(14, 30) },
      OCT8(),
    )
    expect(s.todayTotal).toBe(500)
    expect(s.entries.map((e) => [e.id, e.item, e.amount, e.category, e.payment, e.upiApp, e.time])).toEqual([
      ['b', 'Tea', 50, 'Food', 'UPI', 'GPay', '16:00'],
      ['a', 'Shirt', 450, 'Shopping', 'Cash', undefined, '14:30'],
    ])
    const row = sheets()[OCT]![1]!
    expect([row[1], row[5], row[12]]).toEqual([50, 450, 500]) // Food, Shopping, Total
  })

  it('to another day in another month: leaves the old day, joins the new one', async () => {
    await addExpense({ ...base, id: 'a' }, OCT8())
    const s = await updateExpense({ ...base, id: 'a', originalId: 'a', originalDay: OCT8(), at: new Date(2026, 8, 30, 20, 0) }, OCT8())
    expect(s).toMatchObject({ day: '30/09/2026', todayTotal: 300 })
    expect(sheets()[OCT]).toHaveLength(1) // only the header: the emptied day row is gone
    expect(sheets()[SEP]![1]!.slice(0, 2)).toEqual(['30/09/2026', 300])
    expect((await loadExpenses(OCT8())).todayTotal).toBe(0)
  })

  it('is applied once, even when the response is lost and it is retried', async () => {
    await addExpense({ ...base, id: 'a' }, OCT8())
    const edit = { ...base, id: 'a', originalId: 'a', originalDay: OCT8(), amount: 120, at: OCT8(9) }
    fake.loseNextWriteResponse()
    await expect(updateExpense(edit, OCT8())).rejects.toMatchObject({ kind: 'network' })
    const s = await updateExpense(edit, OCT8())
    expect(s.todayTotal).toBe(120)
    expect(s.entries).toHaveLength(1)
    // And moved to another day, retried:
    const move = { ...edit, at: new Date(2026, 9, 7, 9) }
    fake.loseNextWriteResponse()
    await expect(updateExpense(move, OCT8())).rejects.toMatchObject({ kind: 'network' })
    expect((await updateExpense(move, OCT8())).todayTotal).toBe(120)
    expect((await loadExpenses(OCT8())).entries).toHaveLength(0)
  })

  it('an autopay or subscription entry gets a new id; it is not added back on the next catch-up', async () => {
    setAutopays([{ key: 'jar', item: 'Jar', amount: 70, category: 'Savings', payment: 'UPI', upiApp: 'GPay', firstDay: OCT8() }])
    await applyAutopays(OCT8())
    const s = await updateExpense(
      { id: 'jar-edit', originalId: 'autopay:jar:08/10/2026', originalDay: OCT8(), amount: 100, category: 'Savings', item: 'Jar', payment: 'UPI', upiApp: 'GPay', at: OCT8(0, 0) },
      OCT8(),
    )
    expect(s.todayTotal).toBe(100)
    expect(await applyAutopays(OCT8())).toBe(0)
    expect((await loadExpenses(OCT8())).todayTotal).toBe(100)
  })
})

describe('subscriptions', () => {
  const netflix = { id: 'nf', name: 'Netflix', amount: 199, day: 5, payment: 'UPI' as const, upiApp: 'GPay' as const }

  it('are kept in a Subscriptions sheet after the month sheets; first charge is the next due day', async () => {
    await addSession({ id: 's', topic: 'React', duration: 30 }, OCT8())
    const list = await addSubscription(netflix, OCT8())
    expect(list).toMatchObject([{ id: 'nf', name: 'Netflix', amount: 199, day: 5, payment: 'UPI', upiApp: 'GPay' }])
    expect(Object.keys(sheets())).toEqual(['Oct 2026 - Study', 'Sheet1', 'Subscriptions']) // month sheets first
    expect(sheets().Subscriptions).toEqual([
      ['ID', 'Name', 'Amount', 'Day', 'Payment', 'UPI app', 'Starts'],
      ['nf', 'Netflix', 199, 5, 'UPI', 'GPay', '08/10/2026'],
    ])
    expect(nextCharge(list[0]!, OCT8())).toEqual(new Date(2026, 10, 5)) // 5 Oct has passed: 5 Nov
    expect(await applyAutopays(OCT8())).toBe(0) // nothing due yet
    // Adding it again (a retry) changes nothing.
    await addSubscription(netflix, OCT8())
    expect(sheets().Subscriptions).toHaveLength(2)
  })

  it('are added on their day, catching up on months the app was not opened', async () => {
    await addSubscription(netflix, OCT8())
    expect(await applyAutopays(new Date(2027, 0, 20))).toBe(3) // 5 Nov, 5 Dec, 5 Jan
    const nov = sheets()['Nov 2026 - Expenses']!
    expect(nov[1]!.slice(0, 1)).toEqual(['05/11/2026'])
    expect(JSON.parse(nov[1]![13] as string)).toMatchObject([
      { id: 'autopay:sub-nf:05/11/2026', item: 'Netflix', amount: 199, category: 'Subscriptions', payment: 'UPI', upiApp: 'GPay', auto: true },
    ])
    expect(await applyAutopays(new Date(2027, 0, 20))).toBe(0)
  })

  it('on the 31st are charged on the last day of shorter months', async () => {
    await addSubscription({ ...netflix, id: 'gym', name: 'Gym', day: 31 }, OCT8())
    await applyAutopays(new Date(2027, 2, 31))
    const days = Object.entries(sheets())
      .filter(([n]) => n.endsWith('Expenses'))
      .flatMap(([, rows]) => rows.slice(1).map((r) => r[0]))
    expect(days.sort()).toEqual(['28/02/2027', '30/11/2026', '31/01/2027', '31/03/2027', '31/10/2026', '31/12/2026'])
  })

  it('skip a day where the same subscription was already entered by hand', async () => {
    await addSubscription({ ...netflix, day: 9 }, OCT8())
    await addExpense({ id: 'hand', amount: 199, category: 'Subscriptions', item: 'netflix', payment: 'UPI' }, new Date(2026, 9, 9, 8))
    expect(await applyAutopays(new Date(2026, 9, 9, 12))).toBe(0)
  })

  it('stop when removed; charges already added stay', async () => {
    await addSubscription({ ...netflix, day: 9 }, OCT8())
    await applyAutopays(new Date(2026, 9, 9))
    expect(await removeSubscription('nf')).toEqual([])
    expect(await loadSubscriptions()).toEqual([])
    expect(await applyAutopays(new Date(2026, 11, 31))).toBe(0)
    expect((await loadExpenses(new Date(2026, 9, 9))).todayTotal).toBe(199)
  })

  it('a deleted charge is not added back', async () => {
    await addSubscription({ ...netflix, day: 9 }, OCT8())
    await applyAutopays(new Date(2026, 9, 9))
    await deleteExpense('autopay:sub-nf:09/10/2026', new Date(2026, 9, 9))
    expect(await applyAutopays(new Date(2026, 9, 10))).toBe(0)
    expect((await loadExpenses(new Date(2026, 9, 9))).todayTotal).toBe(0)
  })
})
