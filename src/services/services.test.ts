import * as XLSX from 'xlsx'
import { beforeEach, describe, expect, it, vi } from 'vitest'
import { createFakeGraph, fromBase64, toBase64, type FakeGraph, type FakeOptions } from '../dev/fakeGraph'
import { base64ToSheets, sheetsToBase64, type Sheets } from '../dev/xlsxFixtures'
import { setFileTarget } from './config'
import { addExpense, deleteExpense, EXPENSE_HEADERS, loadExpenses, paymentLabel } from './expenses'
import { configureGraph, GraphError } from './graphClient'
import { addSession, deleteSession, loadStudy, STUDY_HEADERS } from './study'
import { applyAutopays, loadExpensesWithAutopay, setAutopays, type Autopay } from './autopay'
import { forgetWorkbook } from './workbook'

const SEP30 = (h = 10, m = 0) => new Date(2026, 8, 30, h, m)
const OCT1 = new Date(2026, 9, 1, 0, 5)
const EXP = 'Sep 2026 - Expenses'
const STU = 'Sep 2026 - Study'

let fake: FakeGraph
const sheets = () => base64ToSheets(fake.state.file!.base64)

/** A fresh "page load" against a OneDrive file containing `initial` (null = the file doesn't exist). */
function setup(initial: Sheets | null = {}, options: FakeOptions = {}) {
  forgetWorkbook()
  setFileTarget({ driveId: 'D1', itemId: 'fake-item' })
  fake = createFakeGraph(
    initial === null ? { file: null } : { file: { name: 'MyTracker.xlsx', eTag: '"{START},1"', base64: sheetsToBase64(initial) } },
    undefined,
    options,
  )
  configureGraph({ getToken: async () => 't', fetcher: fake.fetch })
}

/** Change the file as if saved from Excel on another device. */
const editElsewhere = (edit: (s: Sheets) => void) => {
  const s = sheets()
  edit(s)
  fake.replaceContent(sheetsToBase64(s))
}

let n = 0
const id = () => `id-${++n}`
const expRow = (food: number, details: unknown[] = []) => ['30/09/2026', food, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, food, JSON.stringify(details)]

describe('the OneDrive file', () => {
  beforeEach(() => setup())

  it('creates this month’s sheet with headers on first write, leaving existing sheets alone', async () => {
    await addExpense({ id: id(), amount: 450, category: 'Food', payment: 'Cash', item: 'Starbucks' }, SEP30(9, 5))
    const s = sheets()
    expect(Object.keys(s)).toEqual([EXP, 'Sheet1']) // month sheets first, other sheets after
    expect(s[EXP]![0]).toEqual(EXPENSE_HEADERS)
    expect(s[EXP]![1]!.slice(0, 13)).toEqual(['30/09/2026', 450, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 450])
  })

  it('doesn’t grow the file on every save when Excel’s theme has non-ASCII font names', async () => {
    // Excel's default theme lists East Asian fonts; SheetJS used to re-encode them on each save,
    // doubling the theme every time until the file reached 42 MB.
    const wb = XLSX.read(fromBase64(sheetsToBase64({})), { type: 'array', cellStyles: true })
    const theme = (wb as unknown as { Themes: { raw: string } }).Themes.raw.replace('</a:minorFont>', '<a:font script="Jpan" typeface="游ゴシック"/></a:minorFont>')
    fake.replaceContent(toBase64(XLSX.write(wb, { type: 'array', bookType: 'xlsx', themeXLSX: theme } as XLSX.WritingOptions)))
    const sizes: number[] = []
    for (let i = 0; i < 6; i++) {
      await addExpense({ id: id(), amount: 10, category: 'Food', payment: 'Cash', item: `Chai ${i}` }, SEP30(9, i))
      sizes.push(fromBase64(fake.state.file!.base64).byteLength)
    }
    expect(sizes[5]! - sizes[1]!).toBeLessThan(2000)
  })

  it('stores the payment method in Details, with the UPI app only for UPI', async () => {
    await addExpense({ id: id(), amount: 120, category: 'Food', payment: 'UPI', upiApp: 'GPay', item: 'Chai' }, SEP30(9, 5))
    const s = await addExpense(
      { id: id(), amount: 900, category: 'Shopping', payment: 'Debit Card', upiApp: 'Paytm', item: 'Shoes' },
      SEP30(10, 0),
    )
    const details = JSON.parse(String(sheets()[EXP]![1]![13]))
    expect(details[0]).toMatchObject({ payment: 'UPI', upiApp: 'GPay' })
    expect(details[1]).toMatchObject({ payment: 'Debit Card' })
    expect(details[1]).not.toHaveProperty('upiApp')
    expect(s.entries.map(paymentLabel)).toEqual(['UPI · GPay', 'Debit Card'])
  })

  it('shows entries saved before payment methods existed without a payment', async () => {
    setup({ [EXP]: [EXPENSE_HEADERS, expRow(50, [{ id: 'old', item: 'Tea', amount: 50, category: 'Food', time: '08:00' }])] })
    const s = await loadExpenses(SEP30())
    expect(s.entries[0]).toMatchObject({ item: 'Tea', payment: undefined })
    expect(paymentLabel(s.entries[0]!)).toBe('')
  })

  it('totals study minutes for the whole month, including today', async () => {
    setup({ [STU]: [STUDY_HEADERS, ['28/09/2026', 90, '[]'], ['29/09/2026', 45, '[]'], ['', 'stray', '']] })
    expect(await loadStudy(SEP30())).toMatchObject({ todayMinutes: 0, monthMinutes: 135 })
    const s = await addSession({ id: id(), topic: 'React', duration: 30 }, SEP30())
    expect(s).toMatchObject({ todayMinutes: 30, monthMinutes: 165 })
  })

  it('reads nothing and writes nothing just by loading', async () => {
    expect(await loadExpenses(SEP30())).toMatchObject({ todayTotal: 0, monthTotal: 0, entries: [] })
    expect(await loadStudy(SEP30())).toMatchObject({ todayMinutes: 0, sessions: [] })
    expect(fake.calls.filter((c) => c === 'PUT content')).toHaveLength(0)
    expect(Object.keys(sheets())).toEqual(['Sheet1'])
  })

  it('creates MyTracker.xlsx at the top of the OneDrive when there is none', async () => {
    setup(null)
    expect(await loadExpenses(SEP30())).toMatchObject({ todayTotal: 0, entries: [] })
    expect(fake.calls.filter((c) => c === 'PUT new file')).toHaveLength(1)
    expect(fake.state.file?.name).toBe('MyTracker.xlsx')
    const s = await addExpense({ id: id(), amount: 12, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    expect(s.todayTotal).toBe(12)
    expect(Object.keys(sheets())).toEqual([EXP, 'Subscriptions'])
    expect(fake.calls.filter((c) => c === 'PUT new file')).toHaveLength(1) // made once
  })

  it('another account (refused the configured file) uses its own, without the built-in autopays', async () => {
    setup({ [EXP]: [EXPENSE_HEADERS, expRow(50)] }, { itemIds: ['theirs'] })
    const original = fake.fetch
    // The configured file is someone else's: Microsoft refuses it.
    configureGraph({ getToken: async () => 't', fetcher: (input, init) => (String(input).includes('fake-item') ? Promise.resolve(new Response(JSON.stringify({ error: { code: 'accessDenied' } }), { status: 403 })) : original(input, init)) })
    setAutopays([{ key: 'jar', item: 'Jar', amount: 70, category: 'Savings', payment: 'UPI', firstDay: new Date(2026, 8, 29) }])
    const s = await loadExpensesWithAutopay(SEP30())
    expect(s.todayTotal).toBe(50) // its own MyTracker.xlsx, found by name; no Jar added to it
    expect(fake.calls).toContain('GET by name')
    expect(fake.calls).not.toContain('PUT content')
  })

  it('accepts a short item ID and retries it in the full "<driveId>!<id>" form', async () => {
    setup({}, { itemIds: ['D1!s4c19'] })
    setFileTarget({ driveId: 'D1', itemId: 's4c19' })
    await addExpense({ id: id(), amount: 5, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    expect(sheets()[EXP]).toHaveLength(2)
  })

  it('downloads through the pre-authenticated URL (no bearer token sent there)', async () => {
    const s = await loadExpenses(SEP30()) // the fake rejects downloads that carry Authorization
    expect(s.todayTotal).toBe(0)
    expect(fake.calls).toEqual(['GET item', 'GET download'])
  })

  it('reaches the file through /me/drive when OneDrive rejects the /drives/{driveId} address', async () => {
    setup({ [EXP]: [EXPENSE_HEADERS, expRow(50)] }, { rejectDrivePaths: true })
    expect((await loadExpenses(SEP30())).todayTotal).toBe(50)
    const rejected = fake.calls.filter((c) => c === 'GET drives path').length
    expect(rejected).toBe(2) // the configured id, then its full "<driveId>!<id>" form
    const s = await addExpense({ id: id(), amount: 5, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    expect(s.todayTotal).toBe(55)
    // The working address is remembered: no more rejected calls.
    expect(fake.calls.filter((c) => c.endsWith('drives path'))).toHaveLength(rejected)
    expect(fake.calls.filter((c) => c === 'PUT content')).toHaveLength(1)
  })

  it('gives up on a request that never answers, and a retry starts afresh', async () => {
    vi.useFakeTimers()
    try {
      fake.hangNext()
      const stuck = loadExpenses(SEP30())
      const failed = expect(stuck).rejects.toMatchObject({ kind: 'network', message: expect.stringContaining('taking too long') })
      await vi.advanceTimersByTimeAsync(25_000)
      await failed
    } finally {
      vi.useRealTimers()
    }
    expect((await loadExpenses(SEP30())).todayTotal).toBe(0)
  })

  it('keeps month sheets newest first, Expenses before Study, other sheets after them', async () => {
    setup({
      'Notes': [['mine']],
      [EXP]: [EXPENSE_HEADERS, expRow(50)],
      [STU]: [STUDY_HEADERS, ['30/09/2026', 30, '[]']],
    })
    await addSession({ id: id(), topic: 'React', duration: 30 }, OCT1)
    await addExpense({ id: id(), amount: 5, category: 'Food', payment: 'Cash', item: 'x' }, OCT1)
    expect(Object.keys(sheets())).toEqual(['Oct 2026 - Expenses', 'Oct 2026 - Study', EXP, STU, 'Notes'])
    // A backdated entry in an older month slots in by date, not at the front.
    await addExpense({ id: id(), amount: 5, category: 'Food', payment: 'Cash', item: 'y', at: new Date(2026, 7, 20) }, OCT1)
    expect(Object.keys(sheets())).toEqual(['Oct 2026 - Expenses', 'Oct 2026 - Study', EXP, STU, 'Aug 2026 - Expenses', 'Notes'])
  })

  it('puts an existing workbook in order when it opens, once, and leaves an ordered one alone', async () => {
    setup({
      [EXP]: [EXPENSE_HEADERS, expRow(50)],
      [STU]: [STUDY_HEADERS, ['30/09/2026', 30, '[]']],
      'Oct 2026 - Expenses': [EXPENSE_HEADERS, ['01/10/2026', 5, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 5, '[]']],
    })
    await loadExpensesWithAutopay(OCT1)
    expect(Object.keys(sheets())).toEqual(['Oct 2026 - Expenses', EXP, STU])
    expect(sheets()['Oct 2026 - Expenses']![1]!.slice(0, 2)).toEqual(['01/10/2026', 5]) // data untouched
    const puts = fake.calls.filter((c) => c === 'PUT content').length
    expect(puts).toBe(1)
    forgetWorkbook()
    await loadExpensesWithAutopay(OCT1)
    expect(fake.calls.filter((c) => c === 'PUT content')).toHaveLength(puts) // already in order: no upload
  })

  it('saves straight onto the copy already loaded, without asking for the version again', async () => {
    await loadExpenses(SEP30())
    fake.calls.length = 0
    await addExpense({ id: id(), amount: 5, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    expect(fake.calls).toEqual(['PUT content'])
  })

  it('stays fast when Excel declares a sheet far beyond its data', async () => {
    const ws = XLSX.utils.aoa_to_sheet([EXPENSE_HEADERS, expRow(50, [{ id: 'old', item: 'Tea', amount: 50, category: 'Food', time: '08:00' }])])
    // Excel can declare all 1,048,576 rows after whole-column formatting; 300k keeps the fixture quick to build.
    ws['!ref'] = 'A1:N300000'
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, EXP)
    fake.replaceContent(toBase64(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer))
    const started = performance.now()
    expect((await loadExpenses(SEP30())).todayTotal).toBe(50)
    const s = await addExpense({ id: id(), amount: 5, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    expect(s.todayTotal).toBe(55)
    expect((await deleteExpense('old', SEP30())).todayTotal).toBe(5)
    expect(performance.now() - started).toBeLessThan(1500) // several seconds per step when the range was walked
    expect(sheets()[EXP]).toHaveLength(2)
  }, 30_000)

  it('falls back to downloading through Graph when the download link is refused', async () => {
    setup({ [EXP]: [EXPENSE_HEADERS, expRow(50)] })
    fake.failNextDownload(400, 'invalidRequest')
    const s = await loadExpenses(SEP30())
    expect(s.todayTotal).toBe(50)
    expect(fake.calls).toEqual(['GET item', 'GET download', 'GET content'])
  })

  it('names the status and code of an unrecognised rejection', async () => {
    fake.failNext(405, 'methodNotAllowed')
    await expect(loadExpenses(SEP30())).rejects.toMatchObject({ kind: 'unknown', message: 'Excel rejected the request (405 methodNotAllowed, GET item (drives): methodNotAllowed).' })

  })

  it('reuses the downloaded copy while the eTag is unchanged', async () => {
    await loadExpenses(SEP30())
    await loadStudy(SEP30())
    expect(fake.calls.filter((c) => c === 'GET download')).toHaveLength(1)
    await addExpense({ id: id(), amount: 5, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    await loadExpenses(SEP30()) // our own upload's eTag is cached: no re-download
    expect(fake.calls.filter((c) => c === 'GET download')).toHaveLength(1)
  })

  it('keeps formulas, other sheets and column widths it doesn’t touch', async () => {
    const wb = XLSX.utils.book_new()
    const notes = XLSX.utils.aoa_to_sheet([['Budget', 1000], ['Left', { f: 'B1-500', v: 500 }]])
    notes['!cols'] = [{ wch: 30 }]
    XLSX.utils.book_append_sheet(wb, notes, 'Notes')
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([EXPENSE_HEADERS, ['29/09/2026', 10, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 10, '[]']]), EXP)
    fake.state.file!.base64 = toBase64(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer)

    await addExpense({ id: id(), amount: 5, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    const after = XLSX.read(fromBase64(fake.state.file!.base64), { type: 'array', cellStyles: true })
    expect(after.SheetNames).toEqual([EXP, 'Notes']) // month sheets first; Notes keeps its contents
    expect(after.Sheets.Notes!.B2!.f).toBe('B1-500')
    expect(after.Sheets.Notes!['!cols']![0]!.wch).toBe(30)
    expect(base64ToSheets(fake.state.file!.base64)[EXP]![1]).toEqual(['29/09/2026', 10, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 10, '[]'])
  })
})

describe('expenses', () => {
  beforeEach(() => setup())

  it('keeps exactly one row per day and accumulates categories', async () => {
    await addExpense({ id: id(), amount: 200, category: 'Food', payment: 'Cash', item: "McDonald's" }, SEP30(14, 20))
    await addExpense({ id: id(), amount: 350, category: 'Food', payment: 'Cash', item: 'Dinner' }, SEP30(20, 15))
    const s = await addExpense({ id: id(), amount: 500, category: 'Vehicle', payment: 'Cash', item: 'Petrol' }, SEP30(18, 45))

    const rows = sheets()[EXP]!
    expect(rows).toHaveLength(2)
    expect(rows[1]!.slice(0, 13)).toEqual(['30/09/2026', 550, 500, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1050])
    expect(JSON.parse(rows[1]![13] as string)).toMatchObject([
      { item: "McDonald's", amount: 200, category: 'Food', time: '14:20' },
      { item: 'Dinner', amount: 350, category: 'Food', time: '20:15' },
      { item: 'Petrol', amount: 500, category: 'Vehicle', time: '18:45' },
    ])
    expect(s).toMatchObject({ todayTotal: 1050, monthTotal: 1050 })
  })

  it('allows duplicate item names and empty descriptions', async () => {
    await addExpense({ id: id(), amount: 100, category: 'Food', payment: 'Cash', item: 'Chai' }, SEP30())
    await addExpense({ id: id(), amount: 100, category: 'Food', payment: 'Cash', item: 'Chai' }, SEP30())
    const s = await addExpense({ id: id(), amount: 5, category: 'Other', payment: 'Cash', item: '   ' }, SEP30())
    expect(s.entries.map((e) => e.item)).toEqual(['Chai', 'Chai', ''])
    expect(s.todayTotal).toBe(205)
  })

  it('does not double-save a resubmitted entry', async () => {
    const same = { id: 'retry-me', amount: 99, category: 'Shopping' as const, payment: 'Cash' as const, item: 'Socks' }
    await addExpense(same, SEP30())
    const s = await addExpense(same, SEP30())
    expect(s).toMatchObject({ todayTotal: 99 })
    expect(s.entries).toHaveLength(1)
    expect(fake.calls.filter((c) => c === 'PUT content')).toHaveLength(1)
  })

  it('finds today’s row when Excel turned the date into a serial number, and leaves that cell as it was', async () => {
    setup({ [EXP]: [EXPENSE_HEADERS, [46295, 5, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 5, '[]']] })
    await addExpense({ id: id(), amount: 1, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    expect(sheets()[EXP]).toHaveLength(2)
    expect(sheets()[EXP]![1]!.slice(0, 2)).toEqual([46295, 6])
  })

  it('reloads the same data after a refresh', async () => {
    await addExpense({ id: id(), amount: 450, category: 'Food', payment: 'Cash', item: 'Starbucks' }, SEP30())
    forgetWorkbook()
    const s = await loadExpenses(SEP30())
    expect(s).toMatchObject({ todayTotal: 450, monthTotal: 450 })
    expect(s.entries[0]).toMatchObject({ item: 'Starbucks' })
  })

  it('serialises concurrent submissions without losing either', async () => {
    await Promise.all([
      addExpense({ id: id(), amount: 1, category: 'Food', payment: 'Cash', item: 'a' }, SEP30()),
      addExpense({ id: id(), amount: 2, category: 'Food', payment: 'Cash', item: 'b' }, SEP30()),
    ])
    expect((await loadExpenses(SEP30())).todayTotal).toBe(3)
  })
})

describe('study', () => {
  beforeEach(() => setup())

  it('accumulates sessions in one row per day', async () => {
    await addSession({ id: id(), topic: 'React', duration: 90 }, SEP30(10))
    const s = await addSession({ id: id(), topic: 'AWS', duration: 105 }, SEP30(20))
    const rows = sheets()[STU]!
    expect(rows[0]).toEqual(STUDY_HEADERS)
    expect(rows).toHaveLength(2)
    expect(rows[1]!.slice(0, 2)).toEqual(['30/09/2026', 195])
    expect(JSON.parse(rows[1]![2] as string)).toMatchObject([
      { topic: 'React', duration: 90, time: '10:00' },
      { topic: 'AWS', duration: 105, time: '20:00' },
    ])
    expect(s.todayMinutes).toBe(195)
  })

  it('files a session at the picked date and time, and returns that day', async () => {
    await addSession({ id: id(), topic: 'React', duration: 30 }, SEP30(10))
    const s = await addSession({ id: id(), topic: 'AWS', duration: 60, at: new Date(2026, 8, 29, 21, 5) }, SEP30(11))
    const rows = sheets()[STU]!
    expect(rows.slice(1).map((r) => r.slice(0, 2))).toEqual([
      ['30/09/2026', 30],
      ['29/09/2026', 60],
    ])
    expect(JSON.parse(rows[2]![2] as string)).toMatchObject([{ topic: 'AWS', time: '21:05' }])
    expect(s).toMatchObject({ day: '29/09/2026', todayMinutes: 60, monthMinutes: 90 })
    expect(s.sessions.map((x) => x.topic)).toEqual(['AWS'])
  })
})

describe('backdated expenses', () => {
  beforeEach(() => setup())

  it('go to that day, even in the previous month, and return that day', async () => {
    await addExpense({ id: id(), amount: 100, category: 'Food', payment: 'Cash', item: 'Breakfast' }, OCT1)
    const s = await addExpense(
      { id: id(), amount: 450, category: 'Food', payment: 'Cash', item: 'Dinner', at: new Date(2026, 8, 30, 21, 30) },
      OCT1,
    )
    expect(sheets()[EXP]![1]!.slice(0, 2)).toEqual(['30/09/2026', 450])
    expect(JSON.parse(sheets()[EXP]![1]![13] as string)).toMatchObject([{ item: 'Dinner', time: '21:30' }])
    expect(sheets()['Oct 2026 - Expenses']![1]!.slice(0, 2)).toEqual(['01/10/2026', 100])
    expect(s).toMatchObject({ day: '30/09/2026', todayTotal: 450, monthTotal: 450 })
    expect(s.entries.map((e) => e.item)).toEqual(['Dinner'])
    // Loading a past day shows that day; autopays are still caught up to today.
    const today = await loadExpenses(OCT1)
    expect(today).toMatchObject({ day: '01/10/2026', todayTotal: 100 })
  })

  it('earlier today land in today with their own time', async () => {
    const s = await addExpense({ id: id(), amount: 60, category: 'Food', payment: 'Cash', item: 'Lunch', at: SEP30(13, 15) }, SEP30(18))
    expect(s.todayTotal).toBe(60)
    expect(s.entries).toMatchObject([{ item: 'Lunch', time: '13:15' }])
  })
})

describe('stale data: every save rebuilds from the latest file', () => {
  beforeEach(() =>
    setup({
      [EXP]: [EXPENSE_HEADERS, expRow(200, [{ id: 'a', item: 'Lunch', amount: 200, category: 'Food', time: '13:00' }])],
      [STU]: [STUDY_HEADERS, ['30/09/2026', 60, JSON.stringify([{ id: 's1', topic: 'React', duration: 60, time: '09:00' }])]],
    }),
  )

  it('adds to the latest category value and total, not a previously read one', async () => {
    expect((await loadExpenses(SEP30())).todayTotal).toBe(200) // the app has seen ₹200

    editElsewhere((s) => {
      s[EXP]![1] = expRow(300, [
        { id: 'a', item: 'Lunch', amount: 200, category: 'Food', time: '13:00' },
        { id: 'b', item: 'Chai', amount: 100, category: 'Food', time: '16:00' },
      ])
    })

    const s = await addExpense({ id: 'c', amount: 150, category: 'Food', payment: 'Cash', item: 'Snacks' }, SEP30(18))
    const row = sheets()[EXP]![1]!
    expect(row[1]).toBe(450)
    expect(row[12]).toBe(450)
    expect((JSON.parse(row[13] as string) as { id: string }[]).map((e) => e.id)).toEqual(['a', 'b', 'c'])
    expect(s).toMatchObject({ todayTotal: 450, monthTotal: 450 })
  })

  it('study: appends to the latest Topics JSON and total', async () => {
    await loadStudy(SEP30())
    editElsewhere((s) => {
      s[STU]![1] = [
        '30/09/2026',
        90,
        JSON.stringify([
          { id: 's1', topic: 'React', duration: 60, time: '09:00' },
          { id: 's2', topic: 'Go', duration: 30, time: '11:00' },
        ]),
      ]
    })
    const s = await addSession({ id: 's3', topic: 'AWS', duration: 45 }, SEP30(20))
    expect(sheets()[STU]![1]!.slice(0, 2)).toEqual(['30/09/2026', 135])
    expect(s.sessions.map((x) => x.id)).toEqual(['s1', 's2', 's3'])
  })

  it('If-Match conflict: another device saves between our download and upload, so we re-apply on their version', async () => {
    fake.changeBeforeNextWrite((state) => {
      const s = base64ToSheets(state.file!.base64)
      s[EXP]![1] = expRow(300, [
        { id: 'a', item: 'Lunch', amount: 200, category: 'Food', time: '13:00' },
        { id: 'phone', item: 'Chai', amount: 100, category: 'Food', time: '16:00' },
      ])
      state.file = { ...state.file!, base64: sheetsToBase64(s), eTag: '"{PHONE},2"' }
    })
    const s = await addExpense({ id: 'c', amount: 150, category: 'Food', payment: 'Cash', item: 'Snacks' }, SEP30(18))
    expect(fake.calls.filter((c) => c === 'PUT content')).toHaveLength(2) // first rejected with 412
    const row = sheets()[EXP]![1]!
    expect(row[1]).toBe(450)
    expect((JSON.parse(row[13] as string) as { id: string }[]).map((e) => e.id)).toEqual(['a', 'phone', 'c'])
    expect(s.todayTotal).toBe(450)
  })

  it('gives up with a clear error if the file keeps changing', async () => {
    const keepChanging = () =>
      fake.changeBeforeNextWrite((state) => {
        state.file = { ...state.file!, eTag: `"{BUSY-${Math.random()}}"` }
        keepChanging()
      })
    keepChanging()
    const before = sheets()
    await expect(addExpense({ id: id(), amount: 1, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())).rejects.toMatchObject({
      kind: 'conflict',
      message: expect.stringMatching(/kept changing/),
    })
    expect(sheets()).toEqual(before)
  })

  it('never touches other days or other sheets', async () => {
    editElsewhere((s) => s[EXP]!.splice(1, 0, ['29/09/2026', 999, 1, 0, 0, 0, 0, 0, 0, 1000, '[{"note":"manual"}]']))
    const before = sheets()
    await addExpense({ id: id(), amount: 1, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    const after = sheets()
    expect(after[EXP]![1]).toEqual(before[EXP]![1])
    expect(after[STU]).toEqual(before[STU])
  })

  it('refuses when a category cell holds text (it would have to overwrite it)', async () => {
    editElsewhere((s) => (s[EXP]![1] = ['30/09/2026', 200, 'keep', 0, 0, 0, 0, 0, 0, 200, '[]']))
    const before = sheets()
    await expect(addExpense({ id: id(), amount: 5, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())).rejects.toMatchObject({ kind: 'data' })
    expect(sheets()).toEqual(before)
  })
})

describe('retries after a lost response', () => {
  beforeEach(() => setup())

  it('expense: the upload landed, the response was lost, the retry is not added twice', async () => {
    await addExpense({ id: 'warm', amount: 50, category: 'Food', payment: 'Cash', item: 'Tea' }, SEP30(8))
    const entry = { id: 'e-1', amount: 500, category: 'Food' as const, payment: 'Cash' as const, item: 'Dinner' }
    fake.loseNextWriteResponse()
    await expect(addExpense(entry, SEP30())).rejects.toMatchObject({ kind: 'network' })
    expect(sheets()[EXP]![1]![1]).toBe(550) // it *was* saved

    const s = await addExpense(entry, SEP30())
    expect(s.entries.map((e) => e.id)).toEqual(['warm', 'e-1'])
    expect(sheets()[EXP]![1]![1]).toBe(550)
  })

  it('study: same logical session is recorded once', async () => {
    await addSession({ id: 'warm', topic: 'Warm-up', duration: 10 }, SEP30(8))
    const session = { id: 'st-1', topic: 'React', duration: 90 }
    fake.loseNextWriteResponse()
    await expect(addSession(session, SEP30())).rejects.toMatchObject({ kind: 'network' })
    const s = await addSession(session, SEP30())
    expect(s.sessions.map((x) => x.id)).toEqual(['warm', 'st-1'])
    expect(s.todayMinutes).toBe(100)
  })

  it('a request that times out is reported as a network problem', async () => {
    configureGraph({
      getToken: async () => 't',
      fetcher: async () => {
        throw new DOMException('timed out', 'TimeoutError')
      },
    })
    await expect(loadExpenses(SEP30())).rejects.toMatchObject({ kind: 'network', message: expect.stringMatching(/too long/) })
  })
})

describe('invalid workbook data is never overwritten', () => {
  const withDetails = (cell: string) => setup({ [EXP]: [EXPENSE_HEADERS, ['30/09/2026', 5, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 5, cell]] })

  it.each([
    ['not JSON', 'oops'],
    ['truncated JSON', '[{"item":"a"'],
    ['an object instead of a list', '{"item":"a"}'],
    ['a number', '42'],
    ['a string', '"hello"'],
  ])('refuses to write when Details is %s', async (_, cell) => {
    withDetails(cell)
    const err = await addExpense({ id: id(), amount: 1, category: 'Food', payment: 'Cash', item: 'x' }, SEP30()).catch((e: unknown) => e)
    expect(err).toMatchObject({ kind: 'data', message: expect.stringMatching(/Details cell contains invalid JSON/) })
    expect(fake.calls).not.toContain('PUT content')
    expect(sheets()[EXP]![1]![13]).toBe(cell)
    expect(await loadExpenses(SEP30())).toMatchObject({ detailsInvalid: true, todayTotal: 5, entries: [] })
  })

  it('treats an empty cell and an empty list as no entries', async () => {
    withDetails('')
    await addExpense({ id: 'x1', amount: 1, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    withDetails('[]')
    const s = await addExpense({ id: 'x2', amount: 1, category: 'Food', payment: 'Cash', item: 'y' }, SEP30())
    expect(s.entries.map((e) => e.id)).toEqual(['x2'])
  })

  it('keeps entries with missing fields or odd ids, and shows what it can', async () => {
    const odd = [null, 7, { amount: '120', category: 'Food' }, { id: 42, item: 'Old', amount: 80 }, { id: 'ok', item: 'Tea', amount: 20, category: 'Food', time: '10:00' }]
    withDetails(JSON.stringify(odd))
    const s = await addExpense({ id: 'new', amount: 30, category: 'Food', payment: 'Cash', item: 'Bun' }, SEP30())
    const stored = JSON.parse(sheets()[EXP]![1]![13] as string) as unknown[]
    expect(stored.slice(0, 5)).toEqual(odd)
    expect(s.entries.map((e) => [e.id, e.item, e.amount])).toEqual([
      [undefined, '', 120],
      [undefined, 'Old', 80],
      ['ok', 'Tea', 20],
      ['new', 'Bun', 30],
    ])
  })

  it('refuses when the Topics cell is invalid', async () => {
    setup({ [STU]: [STUDY_HEADERS, ['30/09/2026', 30, '{broken']] })
    const err = await addSession({ id: id(), topic: 'x', duration: 5 }, SEP30()).catch((e: unknown) => e)
    expect(err).toMatchObject({ kind: 'data', message: expect.stringMatching(/Topics cell contains invalid JSON/) })
    expect(sheets()[STU]![1]).toEqual(['30/09/2026', 30, '{broken'])
    expect(await loadStudy(SEP30())).toMatchObject({ topicsInvalid: true, todayMinutes: 30 })
  })

  it('refuses when Total Duration is not a number', async () => {
    setup({ [STU]: [STUDY_HEADERS, ['30/09/2026', 'about an hour', '[]']] })
    await expect(addSession({ id: id(), topic: 'x', duration: 5 }, SEP30())).rejects.toMatchObject({ kind: 'data' })
  })

  it('refuses a file that isn’t a workbook', async () => {
    setup()
    fake.state.file!.base64 = btoa('this is not a zip')
    fake.state.file!.eTag = '"{GARBAGE}"'
    await expect(addExpense({ id: id(), amount: 1, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())).rejects.toMatchObject({ kind: 'data' })
    expect(fake.calls).not.toContain('PUT content')
  })
})

describe('month and year rollover', () => {
  beforeEach(() => setup())

  it('Sep 30 → Oct 1: creates October sheets, leaves September exactly as it was', async () => {
    await addExpense({ id: id(), amount: 300, category: 'Food', payment: 'Cash', item: 'Dinner' }, SEP30(23, 50))
    await addSession({ id: id(), topic: 'React', duration: 60 }, SEP30(23, 55))
    const september = JSON.stringify({ e: sheets()[EXP], s: sheets()[STU] })

    const e = await addExpense({ id: id(), amount: 40, category: 'Food', payment: 'Cash', item: 'Snack' }, OCT1)
    const st = await addSession({ id: id(), topic: 'Go', duration: 20 }, OCT1)

    expect(JSON.stringify({ e: sheets()[EXP], s: sheets()[STU] })).toBe(september)
    expect(sheets()['Oct 2026 - Expenses']!.map((r) => r[0])).toEqual(['Date', '01/10/2026'])
    expect(sheets()['Oct 2026 - Study']!.map((r) => r[0])).toEqual(['Date', '01/10/2026'])
    expect(e).toMatchObject({ day: '01/10/2026', todayTotal: 40, monthTotal: 40 })
    expect(st).toMatchObject({ day: '01/10/2026', todayMinutes: 20 })
  })

  it('shows zero for the new day before anything is added', async () => {
    await addExpense({ id: id(), amount: 300, category: 'Food', payment: 'Cash', item: 'Dinner' }, SEP30(23, 50))
    expect(await loadExpenses(OCT1)).toMatchObject({ todayTotal: 0, monthTotal: 0, entries: [] })
    expect(await loadStudy(OCT1)).toMatchObject({ todayMinutes: 0, sessions: [] })
  })

  it('uses existing October sheets and their data', async () => {
    setup({
      'Oct 2026 - Expenses': [
        EXPENSE_HEADERS,
        ['01/10/2026', 10, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 10, '[{"id":"pre","item":"x","amount":10,"category":"Food","time":"00:01"}]'],
      ],
    })
    const s = await addExpense({ id: id(), amount: 5, category: 'Food', payment: 'Cash', item: 'y' }, OCT1)
    expect(sheets()['Oct 2026 - Expenses']).toHaveLength(2)
    expect(s).toMatchObject({ todayTotal: 15, monthTotal: 15 })
    expect(s.entries[0]!.id).toBe('pre')
  })

  it('Dec 31 → Jan 1 moves to the new year’s sheets', async () => {
    await addExpense({ id: id(), amount: 100, category: 'Food', payment: 'Cash', item: 'NYE' }, new Date(2026, 11, 31, 23, 59))
    const s = await addExpense({ id: id(), amount: 50, category: 'Food', payment: 'Cash', item: 'New year' }, new Date(2027, 0, 1, 0, 1))
    expect(Object.keys(sheets()).sort()).toEqual(['Dec 2026 - Expenses', 'Jan 2027 - Expenses', 'Sheet1'])
    expect(sheets()['Jan 2027 - Expenses']![1]![0]).toBe('01/01/2027')
    expect(sheets()['Dec 2026 - Expenses']![1]![12]).toBe(100)
    expect(s).toMatchObject({ day: '01/01/2027', todayTotal: 50, monthTotal: 50 })
  })
})

describe('HTTP errors', () => {
  beforeEach(() => setup())

  it.each([
    [401, 'auth'],
    [423, 'locked'],
    [500, 'server'],
    [0, 'network'],
  ] as const)('HTTP %i surfaces as %s and changes nothing', async (status, kind) => {
    const before = fake.state.file!.base64
    fake.failNext(status)
    const err: unknown = await addExpense({ id: id(), amount: 1, category: 'Food', payment: 'Cash', item: 'x' }, SEP30()).catch((e: unknown) => e)
    expect(err).toBeInstanceOf(GraphError)
    expect((err as GraphError).kind).toBe(kind)
    expect(fake.state.file!.base64).toBe(before)
  })

  it('a 403 on one address tries the next; refused everywhere names the account', async () => {
    fake.failNext(403, 'accessDenied')
    const s = await addExpense({ id: id(), amount: 3, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    expect(s.todayTotal).toBe(3)

    setup()
    const before = fake.state.file!.base64
    configureGraph({
      getToken: async () => 't',
      fetcher: async () => new Response(JSON.stringify({ error: { code: 'accessDenied', message: 'Access denied' } }), { status: 403 }),
    })
    const err: unknown = await addExpense({ id: id(), amount: 1, category: 'Food', payment: 'Cash', item: 'x' }, SEP30()).catch((e: unknown) => e)
    expect(err).toMatchObject({ kind: 'forbidden', code: 'accessDenied' })
    expect((err as GraphError).message).toMatch(/403 accessDenied, GET item \(drives\): Access denied.*allow access to your files/)
    expect(fake.state.file!.base64).toBe(before)
  })

  it('retries throttling and transient errors', async () => {
    fake.failNext(503)
    const s = await addExpense({ id: id(), amount: 7, category: 'Food', payment: 'Cash', item: 'x' }, SEP30())
    expect(s.todayTotal).toBe(7)
  })

  it('an upload rejected as locked keeps nothing half-written', async () => {
    await addExpense({ id: id(), amount: 10, category: 'Food', payment: 'Cash', item: 'first' }, SEP30())
    const before = fake.state.file!.base64
    // GET item, (no download: eTag cached), PUT → locked
    fake.calls.length = 0
    const original = fake.fetch
    let puts = 0
    configureGraph({
      getToken: async () => 't',
      fetcher: async (input, init) => {
        if (init?.method === 'PUT' && puts++ === 0) return new Response(JSON.stringify({ error: { code: 'resourceLocked' } }), { status: 423 })
        return original(input, init)
      },
    })
    await expect(addExpense({ id: id(), amount: 20, category: 'Food', payment: 'Cash', item: 'second' }, SEP30())).rejects.toMatchObject({ kind: 'locked' })
    expect(fake.state.file!.base64).toBe(before)
  })
})

describe('daily autopay', () => {
  const OCT = 'Oct 2026 - Expenses'
  const jar = (firstDay: Date): Autopay => ({
    key: 'jar',
    item: 'Jar',
    amount: 70,
    category: 'Savings',
    payment: 'UPI',
    upiApp: 'GPay',
    firstDay,
  })
  const SAVINGS = 3 // column index in EXPENSE_HEADERS
  const OCT2 = new Date(2026, 9, 2, 8, 0)

  beforeEach(() => setup())

  it('adds ₹70 to Savings for every missed day, across the month boundary, in one upload', async () => {
    setAutopays([jar(new Date(2026, 8, 29))])
    expect(await applyAutopays(OCT2)).toBe(4)
    const s = sheets()
    expect(s[EXP]!.slice(1).map((r) => [r[0], r[SAVINGS], r[12]])).toEqual([
      ['29/09/2026', 70, 70],
      ['30/09/2026', 70, 70],
    ])
    expect(s[OCT]!.slice(1).map((r) => [r[0], r[SAVINGS], r[12]])).toEqual([
      ['01/10/2026', 70, 70],
      ['02/10/2026', 70, 70],
    ])
    expect(JSON.parse(String(s[OCT]![2]![13]))).toEqual([
      { id: 'autopay:jar:02/10/2026', item: 'Jar', amount: 70, category: 'Savings', payment: 'UPI', upiApp: 'GPay', time: '00:00', auto: true },
    ])
    expect(fake.calls.filter((c) => c === 'PUT content')).toHaveLength(1)
  })

  it('never adds the same day twice (reloads, other devices)', async () => {
    setAutopays([jar(new Date(2026, 8, 30))])
    await applyAutopays(SEP30())
    forgetWorkbook() // e.g. the phone opening the app afterwards
    expect(await applyAutopays(SEP30(23, 0))).toBe(0)
    expect(sheets()[EXP]!).toHaveLength(2)
    expect(fake.calls.filter((c) => c === 'PUT content')).toHaveLength(1)
  })

  it('joins the day’s existing row and totals, and shows up as an Autopay entry', async () => {
    setup({ [EXP]: [EXPENSE_HEADERS, expRow(405, [{ id: 'a', item: 'Coffee', amount: 405, category: 'Food', time: '03:31' }])] })
    setAutopays([jar(new Date(2026, 8, 30))])
    const s = await loadExpensesWithAutopay(SEP30())
    expect(sheets()[EXP]![1]!.slice(0, 13)).toEqual(['30/09/2026', 405, 0, 70, 0, 0, 0, 0, 0, 0, 0, 0, 475])
    expect(s).toMatchObject({ todayTotal: 475 })
    expect(s.entries.map((e) => [e.item, e.auto])).toEqual([
      ['Coffee', undefined],
      ['Jar', true],
    ])
  })

  it('skips a day where Jar ₹70 was already entered by hand', async () => {
    setup({ [EXP]: [EXPENSE_HEADERS, ['30/09/2026', 0, 0, 70, 0, 0, 0, 0, 0, 0, 0, 0, 70, JSON.stringify([{ id: 'm', item: 'Jar', amount: 70, category: 'Savings', time: '03:39' }])]] })
    setAutopays([jar(new Date(2026, 8, 30))])
    expect(await applyAutopays(SEP30())).toBe(0)
    expect(fake.calls.filter((c) => c === 'PUT content')).toHaveLength(0)
  })

  it('leaves an unreadable day alone but still adds the others', async () => {
    setup({ [EXP]: [EXPENSE_HEADERS, ['29/09/2026', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, '{broken']] })
    setAutopays([jar(new Date(2026, 8, 29))])
    expect(await applyAutopays(SEP30())).toBe(1)
    expect(sheets()[EXP]![1]![13]).toBe('{broken')
    expect(sheets()[EXP]![2]!.slice(0, 4)).toEqual(['30/09/2026', 0, 0, 70])
  })

  it('does nothing before its first day, and loading alone writes nothing then', async () => {
    setAutopays([jar(new Date(2026, 9, 1))])
    expect(await applyAutopays(SEP30())).toBe(0)
    await loadExpensesWithAutopay(SEP30())
    expect(fake.calls.filter((c) => c === 'PUT content')).toHaveLength(0)
  })
})

describe('deleting today’s entries', () => {
  beforeEach(() => setup())

  it('removes an expense and takes it off its category and the total', async () => {
    await addExpense({ id: 'a', amount: 405, category: 'Food', payment: 'Cash', item: 'Coffee' }, SEP30(9))
    await addExpense({ id: 'b', amount: 120.5, category: 'Food', payment: 'Cash', item: 'Lunch' }, SEP30(13))
    await addExpense({ id: 'c', amount: 70, category: 'Savings', payment: 'Cash', item: 'Jar' }, SEP30(14))
    const s = await deleteExpense('b', SEP30(15))
    expect(sheets()[EXP]![1]!.slice(0, 13)).toEqual(['30/09/2026', 405, 0, 70, 0, 0, 0, 0, 0, 0, 0, 0, 475])
    expect(s).toMatchObject({ todayTotal: 475, monthTotal: 475 })
    expect(s.entries.map((e) => e.id)).toEqual(['a', 'c'])
  })

  it('deleting something already gone (other device, retry) changes nothing', async () => {
    await addExpense({ id: 'a', amount: 10, category: 'Food', payment: 'Cash', item: 'Tea' }, SEP30())
    await deleteExpense('a', SEP30())
    const uploads = fake.calls.filter((c) => c === 'PUT content').length
    await deleteExpense('a', SEP30())
    await deleteExpense('nope', SEP30())
    expect(fake.calls.filter((c) => c === 'PUT content')).toHaveLength(uploads)
    expect(sheets()[EXP]!).toEqual([EXPENSE_HEADERS]) // last entry gone → the day's row is gone too
  })

  it('deleting a day’s last entry removes its row and moves later days up', async () => {
    await addExpense({ id: 'x', amount: 50, category: 'Food', payment: 'Cash', item: 'Tea' }, new Date(2026, 8, 29, 9))
    await addExpense({ id: 'y', amount: 80, category: 'Food', payment: 'Cash', item: 'Lunch' }, SEP30())
    const s = await deleteExpense('x', new Date(2026, 8, 29, 20))
    expect(sheets()[EXP]!.map((r) => r[0])).toEqual(['Date', '30/09/2026'])
    expect(s).toMatchObject({ todayTotal: 0, monthTotal: 80 })
    expect((await loadExpenses(SEP30())).entries.map((e) => e.id)).toEqual(['y'])
  })

  it('keeps the row when amounts typed straight into Excel would otherwise be lost', async () => {
    setup({ [EXP]: [EXPENSE_HEADERS, ['30/09/2026', 50, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 50, JSON.stringify([{ id: 'a', item: 'Tea', amount: 20, category: 'Food', time: '09:00' }])]] })
    await deleteExpense('a', SEP30())
    expect(sheets()[EXP]![1]!.slice(0, 14)).toEqual(['30/09/2026', 30, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 30, '[]'])
  })

  it('a deleted autopay stays deleted: it is not added back on the next load', async () => {
    setAutopays([{ key: 'jar', item: 'Jar', amount: 70, category: 'Savings', payment: 'UPI', upiApp: 'GPay', firstDay: new Date(2026, 8, 30) }])
    await applyAutopays(SEP30())
    const s = await deleteExpense('autopay:jar:30/09/2026', SEP30())
    expect(s.entries).toEqual([])
    expect(JSON.parse(String(sheets()[EXP]![1]![13]))).toEqual([{ id: 'autopay:jar:30/09/2026', removed: true }])
    expect(await applyAutopays(SEP30(22))).toBe(0)
    expect((await loadExpenses(SEP30(22))).todayTotal).toBe(0)
  })

  it('refuses to delete when Details is invalid JSON, and changes nothing', async () => {
    setup({ [EXP]: [EXPENSE_HEADERS, ['30/09/2026', 5, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 5, '{broken']] })
    await expect(deleteExpense('a', SEP30())).rejects.toMatchObject({ kind: 'data' })
    expect(sheets()[EXP]![1]![13]).toBe('{broken')
  })

  it('removes a study session and its minutes', async () => {
    await addSession({ id: 's1', topic: 'React', duration: 45 }, SEP30(9))
    await addSession({ id: 's2', topic: 'DSA', duration: 30 }, SEP30(10))
    const s = await deleteSession('s1', SEP30(11))
    expect(sheets()[STU]![1]!.slice(0, 2)).toEqual(['30/09/2026', 30])
    expect(s).toMatchObject({ todayMinutes: 30, monthMinutes: 30 })
    expect(s.sessions.map((x) => x.topic)).toEqual(['DSA'])
  })

  it('removes the study row once its last session is deleted', async () => {
    await addSession({ id: 's1', topic: 'React', duration: 45 }, SEP30(9))
    const s = await deleteSession('s1', SEP30(11))
    expect(sheets()[STU]!).toEqual([STUDY_HEADERS])
    expect(s).toMatchObject({ todayMinutes: 0, monthMinutes: 0, sessions: [] })
  })
})
