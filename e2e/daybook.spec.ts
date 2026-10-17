import AxeBuilder from '@axe-core/playwright'
import { expect, test } from '@playwright/test'
import {
  addExpense,
  addSession,
  DETAILS,
  EXPENSE_HEADERS,
  fake,
  fillExpense,
  monthTotal,
  openTab,
  panel,
  readSheets,
  screenshot,
  start,
  TOTAL,
  todayTotal,
} from './helpers'

const EXP = (d: Date) => `${d.toLocaleString('en-US', { month: 'short' })} ${d.getFullYear()} - Expenses`
const STU = (d: Date) => `${d.toLocaleString('en-US', { month: 'short' })} ${d.getFullYear()} - Study`

test.describe('connect', () => {
  test('first visit shows Connect Microsoft, then the Expenses screen', async ({ page }, info) => {
    await start(page, { signedIn: false })
    await expect(page.getByRole('button', { name: 'Connect Microsoft' })).toBeVisible()
    await screenshot(page, info.project.name, 'connect')
    await page.getByRole('button', { name: 'Connect Microsoft' }).click()
    await expect(page.getByRole('button', { name: 'Connected' })).toBeVisible()
    await expect(page.getByRole('tab', { name: 'Expenses' })).toHaveAttribute('aria-selected', 'true')
  })
})

test.describe('expenses', () => {
  test('empty state, then the full flow: totals, history, one row per day, JSON', async ({ page }, info) => {
    await start(page)
    const p = panel(page, 'expenses')
    await expect(p.getByText('No expenses yet today.')).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹0')
    await screenshot(page, info.project.name, 'expenses-empty')

    await addExpense(page, '200', 'Food', "McDonald's")
    await expect(todayTotal(page, 'expenses')).toHaveText('₹200')

    await addExpense(page, '350', 'Food', 'Dinner')
    await expect(todayTotal(page, 'expenses')).toHaveText('₹550')

    await addExpense(page, '500', 'Vehicle', 'Petrol')
    await expect(todayTotal(page, 'expenses')).toHaveText('₹1,050')
    await expect(monthTotal(page)).toHaveText('₹1,050')

    const sheet = (await readSheets(page))[EXP(new Date())]!
    expect(sheet).toHaveLength(2) // header + one row for today
    expect(sheet[1]!.slice(1, TOTAL + 1)).toEqual([550, 500, ...Array(TOTAL - 3).fill(0), 1050])

    // Duplicate item names stay separate entries.
    await addExpense(page, '300', 'Food', "McDonald's")
    await expect(todayTotal(page, 'expenses')).toHaveText('₹1,350')
    const row = (await readSheets(page))[EXP(new Date())]!
    expect(row).toHaveLength(2)
    const details = JSON.parse(row[1]![DETAILS] as string) as { id: string; item: string; amount: number; category: string }[]
    expect(details.map((d) => [d.item, d.amount, d.category])).toEqual([
      ["McDonald's", 200, 'Food'],
      ['Dinner', 350, 'Food'],
      ['Petrol', 500, 'Vehicle'],
      ["McDonald's", 300, 'Food'],
    ])
    expect(new Set(details.map((d) => d.id)).size).toBe(4)

    // History: newest first, both McDonald's rows present.
    const items = p.getByRole('listitem')
    await expect(items).toHaveCount(4)
    await expect(items.first()).toContainText("McDonald's")
    await expect(items.first()).toContainText('₹300')
    await expect(p.getByText('4 entries')).toBeVisible()
    await screenshot(page, info.project.name, 'expenses-filled')
    await screenshot(page, info.project.name, 'expenses-filled-full', true)
  })

  test('shows a saving state, blocks double submission, then confirms', async ({ page }) => {
    await start(page)
    const p = panel(page, 'expenses')
    await fillExpense(page, '120', 'Shopping', 'Socks')
    const button = p.getByRole('button', { name: 'Add expense' })
    await button.click()
    const saving = p.getByRole('button', { name: /Saving to Excel/ })
    await expect(saving).toBeVisible()
    await expect(saving).toBeDisabled()
    await saving.click({ force: true }) // a second tap while saving does nothing
    await expect(p.getByRole('button', { name: /Added to Excel/ })).toBeVisible()
    await expect(p.getByRole('textbox', { name: 'Amount' })).toHaveValue('')
    await expect(p.getByRole('textbox', { name: 'Where / What' })).toHaveValue('')
    expect(JSON.parse((await readSheets(page))[EXP(new Date())]![1]![DETAILS] as string)).toHaveLength(1)
  })

  test('amount validation', async ({ page }) => {
    await start(page)
    const p = panel(page, 'expenses')
    const amount = p.getByRole('textbox', { name: 'Amount' })
    const button = p.getByRole('button', { name: 'Add expense' })

    await expect(button).toBeDisabled() // empty
    await amount.fill('0')
    await expect(p.getByText('Enter an amount above ₹0')).toBeVisible()
    await expect(button).toBeDisabled()
    await amount.fill('-45')
    await expect(amount).toHaveValue('45') // minus sign can't be typed
    await amount.fill('abc')
    await expect(amount).toHaveValue('')
    await amount.fill('123456.789')
    await expect(amount).toHaveValue('1,23,456.78')
    await expect(button).toBeEnabled()
  })

  test('an empty description is allowed and shows the category', async ({ page }) => {
    await start(page)
    await addExpense(page, '40', 'Utilities', '')
    await expect(panel(page, 'expenses').getByRole('listitem').first()).toContainText('Utilities')
  })

  test('payment method: UPI app dropdown only for UPI; the choice is saved and kept for the next entry', async ({ page }) => {
    await start(page)
    const p = panel(page, 'expenses')
    const upiApp = p.getByRole('combobox', { name: 'UPI app' })
    await expect(p.getByRole('radio', { name: 'UPI' })).toBeChecked() // default
    await expect(upiApp).toHaveValue('GPay')

    await p.getByRole('radio', { name: 'Debit Card' }).check({ force: true })
    await expect(upiApp).toBeHidden()
    await addExpense(page, '900', 'Shopping', 'Shoes')
    await expect(p.getByRole('radio', { name: 'Debit Card' })).toBeChecked() // kept after saving

    await p.getByRole('radio', { name: 'UPI' }).check({ force: true })
    await upiApp.selectOption('Paytm')
    await addExpense(page, '60', 'Food', 'Chai')
    await expect(p.getByRole('listitem').first()).toContainText('UPI · Paytm')
    await expect(p.getByRole('listitem').nth(1)).toContainText('Debit Card')

    const now = new Date()
    const details = JSON.parse(String((await readSheets(page))[EXP(now)]![1]![DETAILS]))
    expect(details[0]).toMatchObject({ item: 'Shoes', payment: 'Debit Card' })
    expect(details[0]).not.toHaveProperty('upiApp')
    expect(details[1]).toMatchObject({ item: 'Chai', payment: 'UPI', upiApp: 'Paytm' })
  })
})

test.describe('delete', () => {
  test('deleting an expense takes two taps and updates Excel and totals', async ({ page }) => {
    await start(page)
    const p = panel(page, 'expenses')
    await addExpense(page, '405', 'Food', 'Coffee')
    await addExpense(page, '120', 'Food', 'Lunch')
    await expect(todayTotal(page, 'expenses')).toHaveText('₹525')

    await page.locator('body').click({ position: { x: 5, y: 5 } })
    await p.getByRole('button', { name: 'Delete Lunch ₹120' }).click()
    await expect(p.getByRole('listitem')).toHaveCount(2) // first tap only asks
    await p.getByRole('button', { name: 'Confirm delete Lunch ₹120' }).click()
    await expect(p.getByRole('listitem')).toHaveCount(1)
    await expect(todayTotal(page, 'expenses')).toHaveText('₹405')
    await expect(monthTotal(page)).toHaveText('₹405')

    const row = (await readSheets(page))[EXP(new Date())]![1]!
    expect(row[1]).toBe(405)
    expect(JSON.parse(String(row[DETAILS])).map((d: { item: string }) => d.item)).toEqual(['Coffee'])
  })

  test('deleting a study session', async ({ page }) => {
    await start(page)
    await openTab(page, 'Study')
    await addSession(page, 'React', '45m')
    await addSession(page, 'DSA', '30m')
    await page.locator('body').click({ position: { x: 5, y: 5 } })
    const p = panel(page, 'study')
    await p.getByRole('button', { name: 'Delete React 45m' }).click()
    await p.getByRole('button', { name: 'Confirm delete React 45m' }).click()
    await expect(p.getByRole('listitem')).toHaveCount(1)
    await expect(todayTotal(page, 'study')).toHaveText('30m')
    expect((await readSheets(page))[STU(new Date())]![1]!.slice(0, 2)).toEqual([expect.any(String), 30])
  })
})

test.describe('dark mode', () => {
  test('toggle switches the whole app and is remembered after reload', async ({ page }) => {
    await start(page)
    const toggle = page.getByRole('button', { name: 'Dark mode' })
    await expect(toggle).toHaveAttribute('aria-pressed', 'false')
    await toggle.click()
    await expect(page.locator('html')).toHaveClass(/dark/)
    const bg = () => page.evaluate(() => getComputedStyle(document.body).backgroundColor)
    expect(await bg()).toBe('rgb(21, 20, 18)')
    await page.reload()
    await expect(page.locator('html')).toHaveClass(/dark/)
    await expect(page.getByRole('button', { name: 'Dark mode' })).toHaveAttribute('aria-pressed', 'true')
    await page.getByRole('button', { name: 'Dark mode' }).click()
    expect(await bg()).toBe('rgb(245, 243, 238)')
  })

  test('has no accessibility violations in dark mode', async ({ page }) => {
    await page.emulateMedia({ reducedMotion: 'reduce' })
    await page.addInitScript(() => localStorage.setItem('daybook:theme', 'dark'))
    await start(page)
    await addExpense(page, '120', 'Food', 'Chai')
    const results = await new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21aa', 'wcag22aa']).analyze()
    expect(results.violations).toEqual([])
  })
})

test.describe('study', () => {
  test('full flow, totals and Topics JSON', async ({ page }, info) => {
    await start(page)
    await openTab(page, 'Study')
    const p = panel(page, 'study')
    await expect(p.getByText('Nothing studied yet today.')).toBeVisible()
    await screenshot(page, info.project.name, 'study-empty')

    await addSession(page, 'React', '1h 30m')
    await expect(todayTotal(page, 'study')).toHaveText('1h 30m')
    await addSession(page, 'AWS', '1h 45m')
    await expect(todayTotal(page, 'study')).toHaveText('3h 15m')

    const sheet = (await readSheets(page))[STU(new Date())]!
    expect(sheet).toHaveLength(2)
    expect(sheet[1]![1]).toBe(195)
    expect((JSON.parse(sheet[1]![2] as string) as { topic: string; duration: number }[]).map((s) => [s.topic, s.duration])).toEqual([
      ['React', 90],
      ['AWS', 105],
    ])
    await expect(p.getByRole('listitem').first()).toContainText('AWS')
    await expect(p.getByRole('listitem').first()).toContainText('1h 45m')
    await screenshot(page, info.project.name, 'study-filled')
  })

  test('duration parsing, quick buttons and validation', async ({ page }) => {
    await start(page)
    await openTab(page, 'Study')
    const p = panel(page, 'study')
    const duration = p.getByRole('textbox', { name: 'Duration' })
    const button = p.getByRole('button', { name: 'Add session' })

    for (const [input, minutes] of [['15m', 15], ['30m', 30], ['45m', 45], ['1h', 60], ['1h 30m', 90], ['2h', 120], ['90m', 90], ['105m', 105]] as const) {
      await duration.fill(input)
      await expect(p.getByText(`= ${minutes} min`)).toBeVisible()
    }
    for (const bad of ['0', '0m', '-10m', 'soon', 'h']) {
      await duration.fill(bad)
      await expect(p.getByText('Try “1h 30m” or “90m”')).toBeVisible()
      await expect(button).toBeDisabled()
    }
    await duration.fill('')
    await expect(button).toBeDisabled()

    // Quick buttons fill the field and show as pressed; a second tap clears it.
    const preset = p.getByRole('button', { name: '1.5h' })
    await preset.click()
    await expect(duration).toHaveValue('1.5h')
    await expect(p.getByText('= 90 min')).toBeVisible()
    await expect(preset).toHaveAttribute('aria-pressed', 'true')
    await preset.click()
    await expect(duration).toHaveValue('')
    await expect(preset).toHaveAttribute('aria-pressed', 'false')
    await preset.click()

    // Topic is required.
    await expect(button).toBeDisabled()
    await p.getByRole('textbox', { name: 'Topic' }).fill('   ')
    await expect(button).toBeDisabled()
    await p.getByRole('textbox', { name: 'Topic' }).fill('TypeScript')
    await expect(button).toBeEnabled()
  })
})

test.describe('persistence and journey', () => {
  test('the final product journey survives closing and reopening the app', async ({ page, context }) => {
    await start(page)
    await addExpense(page, '250', 'Food', "McDonald's")
    await expect(todayTotal(page, 'expenses')).toHaveText('₹250')
    await expect(panel(page, 'expenses').getByRole('listitem').first()).toContainText("McDonald's")
    await openTab(page, 'Study')
    await addSession(page, 'React', '1h 30m')
    await expect(todayTotal(page, 'study')).toHaveText('1h 30m')

    await page.close() // "close the app"
    const reopened = await context.newPage()
    await reopened.goto('/')
    await expect(todayTotal(reopened, 'expenses')).toHaveText('₹250')
    await expect(panel(reopened, 'expenses').getByRole('listitem')).toHaveCount(1)
    await reopened.getByRole('tab', { name: 'Study' }).click()
    await expect(todayTotal(reopened, 'study')).toHaveText('1h 30m')
    await expect(panel(reopened, 'study').getByText('React')).toBeVisible()
  })

  test('refresh keeps data', async ({ page }) => {
    await start(page)
    await addExpense(page, '99', 'Other', 'Stamps')
    await page.reload()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹99')
  })
})

test.describe('failures never lose input', () => {
  test('network failure keeps the entry; retry saves it once', async ({ page }, info) => {
    await start(page)
    const p = panel(page, 'expenses')
    await expect(todayTotal(page, 'expenses')).toHaveText('₹0') // the failure below is for the save, not the first load
    await fillExpense(page, '500', 'Food', 'Dinner')
    await fake.failNext(page, 0)
    await p.getByRole('button', { name: 'Add expense' }).click()
    await expect(p.getByRole('alert')).toContainText("Couldn't save that expense. Couldn't reach Excel.")
    await expect(p.getByRole('alert')).toContainText('Your entry is still here, so try again.')
    await expect(p.getByRole('textbox', { name: 'Amount' })).toHaveValue('500')
    await expect(p.getByRole('textbox', { name: 'Where / What' })).toHaveValue('Dinner')
    await expect(todayTotal(page, 'expenses')).toHaveText('₹0') // no pretend success
    await screenshot(page, info.project.name, 'error-network')

    await p.getByRole('button', { name: 'Add expense' }).click()
    await expect(p.getByRole('button', { name: /Added to Excel/ })).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹500')
    await expect(p.getByRole('listitem')).toHaveCount(1)
  })

  test('write applied but response lost: retry (even after a reload) is not recorded twice', async ({ page }) => {
    await start(page)
    const p = panel(page, 'expenses')
    await addExpense(page, '50', 'Food', 'Tea') // make sure the sheet exists
    await fillExpense(page, '500', 'Food', 'Dinner')
    await fake.loseNextWriteResponse(page)
    await p.getByRole('button', { name: 'Add expense' }).click()
    await expect(p.getByRole('alert')).toContainText("Couldn't save that expense")

    await page.reload() // e.g. the app was closed and reopened
    await expect(p.getByRole('textbox', { name: 'Amount' })).toHaveValue('500')
    await expect(p.getByRole('textbox', { name: 'Where / What' })).toHaveValue('Dinner')
    await p.getByRole('button', { name: 'Add expense' }).click()
    await expect(p.getByRole('button', { name: /Added to Excel/ })).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹550')
    await expect(p.getByRole('listitem')).toHaveCount(2)
  })

  test('same protection for study sessions', async ({ page }) => {
    await start(page)
    await openTab(page, 'Study')
    const p = panel(page, 'study')
    await addSession(page, 'Warm-up', '10m')
    await p.getByRole('textbox', { name: 'Topic' }).fill('React')
    await p.getByRole('textbox', { name: 'Duration' }).fill('90m')
    await fake.loseNextWriteResponse(page)
    await p.getByRole('button', { name: 'Add session' }).click()
    await expect(p.getByRole('alert')).toContainText("Couldn't save that session")
    await p.getByRole('button', { name: 'Add session' }).click()
    await expect(todayTotal(page, 'study')).toHaveText('1h 40m')
    await expect(p.getByRole('listitem')).toHaveCount(2)
  })

  test('session expiry: draft survives reconnect and is saved once', async ({ page }, info) => {
    await start(page)
    const p = panel(page, 'expenses')
    await expect(todayTotal(page, 'expenses')).toHaveText('₹0') // the 401 below is for the save, not the first load
    await fillExpense(page, '500', 'Food', 'Dinner')
    await fake.failNext(page, 401)
    await p.getByRole('button', { name: 'Add expense' }).click()
    await expect(p.getByRole('alert')).toContainText('Microsoft access expired. Sign in again to continue')
    await expect(page.getByText('Your Microsoft session expired.')).toBeVisible()
    await expect(page.getByRole('button', { name: 'Disconnected' })).toBeVisible()
    await screenshot(page, info.project.name, 'session-expired')

    await page.getByRole('button', { name: 'Reconnect' }).click() // mock: reloads, like returning from Microsoft
    await expect(page.getByRole('button', { name: 'Connected' })).toBeVisible()
    await expect(p.getByRole('textbox', { name: 'Amount' })).toHaveValue('500')
    await expect(p.locator('input[value="Food"]')).toBeChecked()
    await expect(p.getByRole('textbox', { name: 'Where / What' })).toHaveValue('Dinner')
    await p.getByRole('button', { name: 'Add expense' }).click()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹500')
    await expect(p.getByRole('listitem')).toHaveCount(1)
  })

  test('load failure explains itself and offers a retry', async ({ page }, info) => {
    await start(page)
    await addExpense(page, '20', 'Food', 'Tea')
    await page.evaluate(() => localStorage.setItem('daybook:mock-fail-next', '0'))
    await page.reload()
    const p = panel(page, 'expenses')
    await expect(p.getByRole('alert')).toContainText("Couldn't reach Excel. Check your connection and try again.")
    await screenshot(page, info.project.name, 'error-load')
    await p.getByRole('button', { name: 'Try again' }).click()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹20')
    await expect(p.getByRole('alert')).toBeHidden()
  })
})

test.describe('workbook data safety', () => {
  test('invalid Details JSON: clear notice, save refused, cell untouched', async ({ page }, info) => {
    const today = new Date()
    const key = `${String(today.getDate()).padStart(2, '0')}/${String(today.getMonth() + 1).padStart(2, '0')}/${today.getFullYear()}`
    await start(page, { sheets: { [EXP(today)]: [EXPENSE_HEADERS, [key, 70, 0, 0, 0, 0, 0, 0, 0, 70, '[{"item":"Lunch"']] } })
    const p = panel(page, 'expenses')
    await expect(p.getByText(/Details cell contains invalid JSON/).first()).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹70')
    await addExpenseExpectingError()
    await screenshot(page, info.project.name, 'invalid-json')
    expect((await readSheets(page))[EXP(today)]![1]).toEqual([key, 70, 0, 0, 0, 0, 0, 0, 0, 70, '[{"item":"Lunch"'])

    async function addExpenseExpectingError() {
      await fillExpense(page, '10', 'Food', 'Tea')
      await p.getByRole('button', { name: 'Add expense' }).click()
      await expect(p.getByRole('alert').last()).toContainText('Your entry is still here.')
      await expect(p.getByRole('textbox', { name: 'Amount' })).toHaveValue('10')
    }
  })

  test('a save made in Excel elsewhere is picked up and added to, never overwritten', async ({ page }) => {
    await start(page)
    await addExpense(page, '200', 'Food', 'Lunch')
    // Someone saves the workbook from Excel on another device (Food 200 → 300, plus an entry).
    const sheets = await readSheets(page)
    const name = EXP(new Date())
    const row = sheets[name]![1]!
    row[1] = 300
    row[TOTAL] = 300
    row[DETAILS] = JSON.stringify([...(JSON.parse(row[DETAILS] as string) as unknown[]), { id: 'excel', item: 'Chai', amount: 100, category: 'Food', time: '16:00' }])
    await fake.setSheets(page, sheets)

    // No reload: the next save starts from the newer file (different eTag), not the app's copy.
    await addExpense(page, '150', 'Food', 'Snacks')
    await expect(todayTotal(page, 'expenses')).toHaveText('₹450')
    const after = (await readSheets(page))[name]!
    expect(after[1]![1]).toBe(450)
    expect((JSON.parse(after[1]![DETAILS] as string) as { item: string }[]).map((e) => e.item)).toEqual(['Lunch', 'Chai', 'Snacks'])
    await expect(panel(page, 'expenses').getByRole('listitem')).toHaveCount(3)
  })

  test('missing OneDrive file: creates MyTracker.xlsx and saves to it', async ({ page }, info) => {
    await start(page, { missingFile: true })
    const p = panel(page, 'expenses')
    await expect(p.getByText('₹0').first()).toBeVisible()
    await fillExpense(page, '10', 'Food', 'Tea')
    await p.getByRole('button', { name: 'Add expense' }).click()
    await expect(p.getByRole('button', { name: /Added to Excel/ })).toBeVisible()
    const sheets = await readSheets(page)
    expect(sheets).not.toBeNull()
    expect(Object.keys(sheets!)).toContain('Subscriptions')
    await screenshot(page, info.project.name, 'missing-file')
  })
})

test.describe('date and time', () => {
  test('defaults to now; picking an earlier day files entries there and shows that day below', async ({ page }, info) => {
    await page.clock.install({ time: new Date(2026, 9, 1, 16, 2, 0) })
    await start(page, {
      sheets: {
        'Sep 2026 - Expenses': [
          EXPENSE_HEADERS,
          ['30/09/2026', 120, 0, 0, 0, 0, 0, 0, 0, 120, JSON.stringify([{ id: 'a', item: 'Lunch', amount: 120, category: 'Food', time: '13:00' }])],
        ],
      },
    })
    const p = panel(page, 'expenses')
    const when = p.getByLabel('Date and time')
    await expect(p.getByText('Today · 16:02')).toBeVisible()
    await expect(when).toHaveValue('2026-10-01T16:02')
    await expect(todayTotal(page, 'expenses')).toHaveText('₹0')

    // A future time can't be saved.
    await fillExpense(page, '40', 'Food', 'Later')
    await when.fill('2026-10-01T18:00')
    await expect(p.getByText('In the future')).toBeVisible()
    await expect(p.getByRole('button', { name: 'Add expense' })).toBeDisabled()

    // Picking yesterday switches everything below to yesterday.
    await when.fill('2026-09-30T21:30')
    await expect(p.getByText('Yesterday · 21:30')).toBeVisible()
    await expect(p.getByText('Yesterday’s activity')).toBeVisible()
    await expect(p.getByText('spent yesterday')).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹120')
    await expect(p.getByText('Sep 2026', { exact: true })).toBeVisible() // month label for another month
    await screenshot(page, info.project.name, 'when-picked')

    await fillExpense(page, '450', 'Food', 'Dinner')
    await p.getByRole('button', { name: 'Add expense' }).click()
    await expect(p.getByRole('button', { name: /Added to Excel/ })).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹570')
    await expect(p.getByText('Yesterday · 21:30')).toBeVisible() // stays picked for the next entry
    const wb = await readSheets(page)
    expect(wb['Sep 2026 - Expenses']![1]!.slice(0, 2)).toEqual(['30/09/2026', 570])
    expect(JSON.parse(wb['Sep 2026 - Expenses']![1]![DETAILS] as string)).toMatchObject([{ item: 'Lunch' }, { item: 'Dinner', time: '21:30' }])
    expect(wb['Oct 2026 - Expenses']).toBeUndefined()

    // ↺ goes back to now, and to today's figures.
    await p.getByRole('button', { name: 'Now' }).click()
    await expect(p.getByText('Today · 16:02')).toBeVisible()
    await expect(p.getByText('Today’s activity')).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹0')

    // Earlier today shows in today's list, in time order.
    await openTab(page, 'Study')
    const s = panel(page, 'study')
    await addSession(page, 'React', '30m')
    await s.getByLabel('Date and time').fill('2026-10-01T09:15')
    await addSession(page, 'AWS', '1h')
    await expect(todayTotal(page, 'study')).toHaveText('1h 30m')
    await expect(s.locator('li p.font-mono')).toHaveText(['16:02', '09:15'])
  })
})

test.describe('month rollover', () => {
  test('Sep 30 → Oct 1 while the app is open', async ({ page }) => {
    await page.clock.install({ time: new Date(2026, 8, 30, 23, 58, 0) })
    await start(page)
    await addExpense(page, '300', 'Food', 'Late dinner')
    await openTab(page, 'Study')
    await addSession(page, 'React', '30m')
    await expect(panel(page, 'study').getByText('Wednesday, 30 September')).toBeVisible()

    await page.clock.runFor('03:00') // past midnight; the app re-checks the date every 30s
    await expect(panel(page, 'study').getByText('Thursday, 1 October')).toBeVisible()
    await expect(todayTotal(page, 'study')).toHaveText('0m')
    await openTab(page, 'Expenses')
    await expect(todayTotal(page, 'expenses')).toHaveText('₹0')
    await expect(monthTotal(page)).toHaveText('₹0')

    await addExpense(page, '40', 'Food', 'Midnight snack')
    const wb = await readSheets(page)
    expect(Object.keys(wb).sort()).toEqual(['Oct 2026 - Expenses', 'Sep 2026 - Expenses', 'Sep 2026 - Study', 'Sheet1'])
    expect(wb['Sep 2026 - Expenses']!.map((r) => r[TOTAL])).toEqual(['Total', 300])
    expect(wb['Oct 2026 - Expenses']![1]!.slice(0, 2)).toEqual(['01/10/2026', 40])
    expect(wb['Sep 2026 - Study']![1]![1]).toBe(30)
  })

  test('Dec 31 → Jan 1', async ({ page }) => {
    await page.clock.install({ time: new Date(2026, 11, 31, 23, 59, 0) })
    await start(page)
    await addExpense(page, '100', 'Food', 'NYE')
    await page.clock.runFor('02:00')
    await expect(todayTotal(page, 'expenses')).toHaveText('₹0')
    await addExpense(page, '50', 'Food', 'New year')
    const wb = await readSheets(page)
    expect(Object.keys(wb).sort()).toEqual(['Dec 2026 - Expenses', 'Jan 2027 - Expenses', 'Sheet1'])
    expect(wb['Jan 2027 - Expenses']![1]![0]).toBe('01/01/2027')
  })
})

test.describe('header menu', () => {
  test('Connected → Disconnect returns to sign-in; workbook data is kept', async ({ page }, info) => {
    await start(page)
    await addExpense(page, '75', 'Food', 'Idli')
    await page.getByRole('button', { name: 'Connected' }).click()
    await expect(page.getByRole('link', { name: 'Add 11 PM reminder to Calendar' })).toHaveAttribute('href', '/daybook-reminder.ics')
    await screenshot(page, info.project.name, 'menu')
    await page.getByRole('button', { name: 'Disconnect Microsoft' }).click()
    await expect(page.getByRole('button', { name: 'Connect Microsoft' })).toBeVisible()
    expect(Object.keys(await readSheets(page))).toContain(EXP(new Date()))

    await page.getByRole('button', { name: 'Connect Microsoft' }).click()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹75')
  })

  test('menu closes with Escape and outside taps', async ({ page }) => {
    await start(page)
    await page.getByRole('button', { name: 'Connected' }).click()
    await page.keyboard.press('Escape')
    await expect(page.getByRole('button', { name: 'Disconnect Microsoft' })).toBeHidden()
    await page.getByRole('button', { name: 'Connected' }).click()
    await page.locator('main').click({ position: { x: 10, y: 10 } })
    await expect(page.getByRole('button', { name: 'Disconnect Microsoft' })).toBeHidden()
  })
})

test.describe('layout', () => {
  test('no horizontal scrolling and nothing hidden behind the tab bar', async ({ page }, info) => {
    await start(page)
    for (let i = 0; i < 6; i++) await addExpense(page, String(100 + i), 'Quick Commerce', 'A fairly long description of groceries ordered late')
    await page.locator('body').click({ position: { x: 5, y: 5 } })
    for (const tab of ['Expenses', 'Study'] as const) {
      await openTab(page, tab)
      expect(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth)).toBe(true)
      await page.evaluate(() => window.scrollTo(0, document.body.scrollHeight))
      const bar = await page.getByRole('tablist').boundingBox()
      const last = page.locator(`#panel-${tab.toLowerCase()} section`).last()
      const box = await last.boundingBox()
      expect(box!.y + box!.height).toBeLessThanOrEqual(bar!.y)
    }
    await page.evaluate(() => window.scrollTo(0, 0))
    await screenshot(page, info.project.name, 'expenses-long', true)
  })

  test('touch devices: the tab bar is visible at rest and tucked away while typing', async ({ page, isMobile }) => {
    test.skip(!isMobile, 'touch only')
    await start(page)
    const bar = page.locator('.tab-bar')
    await expect(page.getByRole('textbox', { name: 'Amount' })).not.toBeFocused() // no autofocus that would hide the bar
    await expect(bar).toBeInViewport()
    await page.getByRole('textbox', { name: 'Amount' }).tap()
    await expect(bar).not.toBeInViewport()
    await page.locator('body').tap({ position: { x: 5, y: 5 } })
    await expect(bar).toBeInViewport()
  })

  test('iPhone Home Screen app: Add expense sits above the tab bar without scrolling', async ({ page }, info) => {
    test.skip(info.project.name !== 'iphone', 'iPhone only')
    // Real standalone viewport minus the notch/home-indicator insets the emulator doesn't apply.
    await page.setViewportSize({ width: 393, height: 852 - 59 - 34 + 16 + 16 })
    await start(page)
    const button = await panel(page, 'expenses').getByRole('button', { name: 'Add expense' }).boundingBox()
    const bar = await page.getByRole('tablist').boundingBox()
    expect(button!.y + button!.height).toBeLessThanOrEqual(bar!.y)
    await screenshot(page, info.project.name, 'fold')
  })
})

test.describe('keyboard and accessibility', () => {
  test('keyboard-only use: autofocus, Enter moves on, arrows pick category and tabs', async ({ page, isMobile }) => {
    test.skip(isMobile, 'desktop keyboard')
    await start(page)
    const p = panel(page, 'expenses')
    await expect(p.getByRole('textbox', { name: 'Amount' })).toBeFocused()
    await page.keyboard.type('450')
    await page.keyboard.press('Enter')
    await expect(p.getByRole('textbox', { name: 'Where / What' })).toBeFocused()
    await p.locator('input[value="Food"]').focus() // the category group
    await page.keyboard.press('ArrowRight')
    await expect(p.locator('input[value="Vehicle"]')).toBeChecked()
    await p.getByRole('textbox', { name: 'Where / What' }).focus()
    await page.keyboard.type('Petrol')
    await page.keyboard.press('Enter')
    await expect(p.getByRole('listitem').first()).toContainText('Vehicle')
    await expect(p.getByRole('textbox', { name: 'Amount' })).toBeFocused() // ready for the next one

    await page.getByRole('tab', { name: 'Expenses' }).focus()
    await page.keyboard.press('ArrowRight')
    await expect(page.getByRole('tab', { name: 'Study' })).toHaveAttribute('aria-selected', 'true')
    await expect(page.getByRole('tab', { name: 'Study' })).toBeFocused()
  })

  test('focus is visible on chips, buttons and tabs', async ({ page, isMobile }) => {
    test.skip(isMobile, 'desktop keyboard')
    await start(page)
    await expect(panel(page, 'expenses').getByRole('textbox', { name: 'Amount' })).toBeFocused()
    // Tab through the page and record the focus indicator of each control we care about.
    const seen: Record<string, string> = {}
    for (let i = 0; i < 12; i++) {
      await page.keyboard.press('Tab')
      const info = await page.evaluate(() => {
        const el = document.activeElement as HTMLElement
        // Category radios are visually hidden; their styled label (next sibling) shows focus.
        const shown = el.matches('input[type=radio]') ? (el.nextElementSibling as HTMLElement) : el
        const style = getComputedStyle(shown)
        return { key: el.getAttribute('role') ?? el.getAttribute('type') ?? el.tagName, outline: style.outlineStyle }
      })
      seen[info.key] ??= info.outline
    }
    expect(Object.keys(seen)).toEqual(expect.arrayContaining(['radio', 'tab']))
    expect(seen.radio).not.toBe('none')
    expect(seen.tab).not.toBe('none')
  })

  for (const screen of ['connect', 'expenses', 'study', 'summary'] as const) {
    test(`no serious accessibility violations: ${screen}`, async ({ page }) => {
      // Measure settled colours, not mid-fade-in (the app shortens animations under reduced motion).
      await page.emulateMedia({ reducedMotion: 'reduce' })
      await start(page, { signedIn: screen !== 'connect' })
      if (screen !== 'connect') await addExpense(page, '10', 'Food', 'Tea')
      if (screen === 'study') {
        await openTab(page, 'Study')
        await addSession(page, 'React', '45m')
      }
      if (screen === 'summary') {
        await openTab(page, 'Summary')
        await expect(panel(page, 'summary').getByText('Where it went')).toBeVisible()
      }
      const results = await new AxeBuilder({ page }).analyze()
      const serious = results.violations.filter((v) => v.impact === 'serious' || v.impact === 'critical')
      expect(serious.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`)).toEqual([])
    })
  }
})

test.describe('edit and subscriptions', () => {
  test('split: paid for four, tick people as they pay back, it comes off your spending', async ({ page }, info) => {
    await page.clock.install({ time: new Date(2026, 9, 8, 20, 0) })
    await start(page)
    const p = panel(page, 'expenses')
    await fillExpense(page, '4000', 'Food', 'Dinner')
    await p.getByRole('button', { name: 'Split with others' }).click()
    const name = p.getByRole('textbox', { name: 'Name of someone you paid for' })
    for (const n of ['Manoj', 'Chetan']) {
      await name.fill(n)
      await name.press('Enter')
    }
    await name.fill('Harshada') // typed but not added: still included
    await expect(p.getByText('4 people · ₹1,000 each · ₹3,000 to get back')).toBeVisible()
    await screenshot(page, info.project.name, 'split-form')
    await p.getByRole('button', { name: 'Add expense' }).click()
    await expect(p.getByRole('button', { name: /Added to Excel/ })).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹4,000')
    await expect(p.getByText('Split 4 ways · ₹3,000 to get back')).toBeVisible()

    const owed = p.getByRole('region', { name: 'Owed to you' })
    await expect(owed.getByText('₹3,000 to get back')).toBeVisible()
    await owed.getByRole('checkbox', { name: /^Chetan paid back/ }).click()
    await expect(owed.getByRole('checkbox', { name: /^Chetan paid back/ })).toBeChecked()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹3,000')
    await expect(owed.getByText('₹2,000 to get back')).toBeVisible()
    await screenshot(page, info.project.name, 'owed')

    const row = (await readSheets(page))['Oct 2026 - Expenses']![1]!
    expect([row[1], row[TOTAL]]).toEqual([3000, 3000])
    expect(JSON.parse(row[DETAILS] as string)[0]).toMatchObject({ amount: 3000, fullAmount: 4000 })

    // Editing keeps who has paid back.
    await p.getByRole('button', { name: 'Edit Dinner ₹3,000' }).click()
    await expect(p.getByRole('textbox', { name: 'Amount' })).toHaveValue('4,000')
    await expect(p.getByRole('list', { name: 'Split with' }).getByRole('listitem')).toHaveCount(3)
  })

  test('split by amount: untick "Split equally", type each share, yours is the rest', async ({ page }, info) => {
    await page.clock.install({ time: new Date(2026, 9, 8, 20, 0) })
    await start(page)
    const p = panel(page, 'expenses')
    await fillExpense(page, '4000', 'Food', 'Dinner')
    await p.getByRole('button', { name: 'Split with others' }).click()
    const name = p.getByRole('textbox', { name: 'Name of someone you paid for' })
    for (const n of ['Manoj', 'Chetan']) {
      await name.fill(n)
      await name.press('Enter')
    }
    await p.getByRole('checkbox', { name: 'Split equally' }).uncheck()
    await expect(p.getByRole('textbox', { name: 'Manoj’s share' })).toHaveValue('1,333.33')
    await p.getByRole('textbox', { name: 'Manoj’s share' }).fill('1500')
    await p.getByRole('textbox', { name: 'Chetan’s share' }).fill('500')
    await expect(p.getByText('You ₹2,000 · ₹2,000 to get back')).toBeVisible()

    await p.getByRole('textbox', { name: 'Your share' }).fill('1000')
    await expect(p.getByText('The shares add up to ₹3,000, not ₹4,000.')).toBeVisible()
    await expect(p.getByRole('button', { name: 'Add expense' })).toBeDisabled()
    await screenshot(page, info.project.name, 'split-by-amount')
    await p.getByRole('textbox', { name: 'Your share' }).fill('2000')
    await p.getByRole('button', { name: 'Add expense' }).click()
    await expect(p.getByRole('button', { name: /Added to Excel/ })).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹4,000')
    const owed = p.getByRole('region', { name: 'Owed to you' })
    await expect(owed.getByRole('checkbox', { name: /^Manoj paid back ₹1,500/ })).toBeVisible()
    await owed.getByRole('checkbox', { name: /^Manoj paid back/ }).click()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹2,500')
  })

  test('extra income: added from the Expenses tab, kept apart from spending, in the Summary', async ({ page }, info) => {
    await page.clock.install({ time: new Date(2026, 9, 8, 20, 0) })
    await start(page)
    const p = panel(page, 'expenses')
    await addExpense(page, '200', 'Food', 'Lunch')
    await p.getByRole('button', { name: 'Add income' }).click()
    const form = p.getByRole('form', { name: 'Add income' })
    await form.getByRole('textbox', { name: 'From / for' }).fill('Logo for Acme')
    await form.getByRole('textbox', { name: 'Amount' }).fill('15000')
    await form.getByRole('radio', { name: 'Bank transfer' }).click()
    await screenshot(page, info.project.name, 'income-form')
    await form.getByRole('button', { name: 'Add income' }).click()
    const section = p.getByRole('region', { name: 'Extra income' })
    await expect(section.getByText('+₹15,000')).toBeVisible()
    await expect(section.getByText('₹15,000 this month')).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹200')
    const income = (await readSheets(page))['Income']!
    expect(income[1]!.slice(0, 5)).toEqual([expect.any(String), '08/10/2026', 'Logo for Acme', 15000, 'Bank transfer'])

    // Part of it passed on: only what's kept counts.
    await section.getByRole('button', { name: 'Deduct from Logo for Acme' }).click()
    const deduct = section.getByRole('form', { name: 'Deduct from Logo for Acme' })
    await deduct.getByRole('textbox', { name: 'Sent to' }).fill('Manoj')
    await deduct.getByRole('textbox', { name: 'Amount sent' }).fill('9000')
    await expect(deduct.getByText('You keep ₹6,000.')).toBeVisible()
    await deduct.getByRole('button', { name: 'Deduct' }).click()
    await expect(section.getByText('+₹6,000')).toBeVisible()
    await expect(section.getByText('₹9,000 to Manoj')).toBeVisible()
    await expect(section.getByText('₹6,000 this month')).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹200')
    await screenshot(page, info.project.name, 'income-deducted')

    await openTab(page, 'Summary')
    const sum = panel(page, 'summary')
    await expect(sum.getByText('Extra income in Oct 2026')).toBeVisible()
    await expect(sum.getByText('kept of ₹15,000 received · ₹9,000 passed on')).toBeVisible()
    await screenshot(page, info.project.name, 'income-summary')
  })

  test('edit fills the form, Update replaces the entry, Cancel goes back to adding', async ({ page }, info) => {
    await page.clock.install({ time: new Date(2026, 9, 8, 18, 0) })
    await start(page)
    const p = panel(page, 'expenses')
    await addExpense(page, '300', 'Food', 'Lunch')
    await addExpense(page, '50', 'Food', 'Tea')

    await p.getByRole('button', { name: 'Edit Lunch ₹300' }).click()
    await expect(p.getByText('Editing “Lunch”')).toBeVisible()
    await expect(p.getByRole('textbox', { name: 'Amount' })).toHaveValue('300')
    await expect(p.getByRole('textbox', { name: 'Where / What' })).toHaveValue('Lunch')
    await expect(p.getByRole('button', { name: 'Update expense' })).toBeVisible()
    await screenshot(page, info.project.name, 'editing')

    await p.getByRole('textbox', { name: 'Amount' }).fill('450')
    await p.locator('label').filter({ hasText: /^Shopping$/ }).click()
    await p.getByRole('textbox', { name: 'Where / What' }).fill('Shirt')
    await p.getByRole('button', { name: 'Update expense' }).click()
    await expect(p.getByRole('button', { name: /Updated in Excel/ })).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹500')
    await expect(p.getByRole('listitem')).toHaveCount(2)
    await expect(p.getByText('Shirt')).toBeVisible()
    await expect(p.getByRole('button', { name: 'Add expense' })).toBeVisible()
    const row = (await readSheets(page))['Oct 2026 - Expenses']![1]!
    expect([row[1], row[5], row[TOTAL]]).toEqual([50, 450, 500]) // Food, Shopping, Total

    await p.getByRole('button', { name: 'Edit Tea ₹50' }).click()
    await p.getByRole('button', { name: 'Cancel' }).click()
    await expect(p.getByText('Editing “Tea”')).toHaveCount(0)
    await expect(p.getByRole('textbox', { name: 'Amount' })).toHaveValue('')
  })

  test('a subscription due today is added at once and listed with its next charge', async ({ page }, info) => {
    await page.clock.install({ time: new Date(2026, 9, 8, 18, 0) })
    await start(page)
    const p = panel(page, 'expenses')
    await expect(todayTotal(page, 'expenses')).toHaveText('₹0')
    await p.getByRole('button', { name: 'Add subscription' }).click()
    const f = p.getByRole('form', { name: 'Add subscription' })
    await f.getByPlaceholder('Netflix').fill('Netflix')
    await f.getByPlaceholder('₹199').fill('199')
    await expect(f.getByText('First charge 8 Oct')).toBeVisible() // today is the 8th: charged today
    await screenshot(page, info.project.name, 'subscription-form')
    await f.getByRole('button', { name: 'Add subscription' }).click()
    await expect(p.getByText('8th of each month · UPI · GPay')).toBeVisible()
    await expect(p.getByText('Next on 8 Nov')).toBeVisible()
    await expect(p.getByText('₹199 a month')).toBeVisible()
    await expect(todayTotal(page, 'expenses')).toHaveText('₹199')
    await expect(p.getByText('Auto', { exact: true })).toBeVisible()
    const wb = await readSheets(page)
    expect(wb.Subscriptions![1]).toEqual([expect.any(String), 'Netflix', 199, 8, 'UPI', 'GPay', '08/10/2026'])
    await screenshot(page, info.project.name, 'subscriptions')
  })
})

test.describe('summary', () => {
  test('month and year totals, categories, savings split out, table view', async ({ page }) => {
    await page.clock.install({ time: new Date(2026, 9, 3, 15, 0) })
    await start(page, {
      sheets: {
        'Sep 2026 - Expenses': [EXPENSE_HEADERS, ['30/09/2026', 400, 0, 0, 0, 0, 0, 0, 0, 400, JSON.stringify([{ id: 'a', item: 'Coffee', amount: 400, category: 'Food', payment: 'UPI', time: '09:00' }])]],
      },
    })
    await addExpense(page, '300', 'Food', 'Lunch')
    await addExpense(page, '1000', 'Savings', 'SIP')
    await openTab(page, 'Summary')
    const p = panel(page, 'summary')

    await expect(p.getByText('Spent in Oct 2026')).toBeVisible()
    await expect(p.getByText('₹300', { exact: true }).first()).toBeVisible()
    await expect(p.getByText('25% less than Sep')).toBeVisible()
    await expect(p.getByText('Saved', { exact: true })).toBeVisible()
    await expect(p.getByText(/^Nothing on Vehicle/)).toBeVisible()

    await p.getByRole('switch', { name: 'Savings' }).click()
    await expect(p.getByText('Spent and saved in Oct 2026')).toBeVisible()
    await expect(p.getByText('₹1,300', { exact: true }).first()).toBeVisible()

    // Every chart value is readable without hovering.
    await p.getByRole('button', { name: /as a table/ }).first().click()
    await expect(p.getByRole('cell', { name: /3 Oct/ })).toBeVisible()
    await expect(p.getByRole('cell', { name: '₹1,300' })).toBeVisible()

    await p.getByRole('radio', { name: 'Year' }).click()
    await expect(p.getByText('Spent and saved in 2026')).toBeVisible()
    await expect(p.getByText('₹1,700', { exact: true }).first()).toBeVisible()
    await p.getByRole('button', { name: 'Previous year' }).click()
    await expect(p.getByText('Spent and saved in 2025')).toBeVisible()
    await expect(p.getByRole('button', { name: 'Next year' })).toBeEnabled()
    await p.getByRole('button', { name: 'Next year' }).click()
    await expect(p.getByRole('button', { name: 'Next year' })).toBeDisabled()

    await p.getByRole('radio', { name: 'Study' }).click()
    await expect(p.getByText('Studied in 2026', { exact: true })).toBeVisible()
    await expect(p.getByText('Nothing studied in 2026.')).toBeVisible()
  })

  test('opening Summary downloads nothing new; it picks up entries added since', async ({ page }) => {
    await start(page)
    await openTab(page, 'Summary')
    await expect(panel(page, 'summary').getByText(/^Spent in/)).toBeVisible()
    await openTab(page, 'Expenses')
    await addExpense(page, '250', 'Shopping', 'Shirt')
    await openTab(page, 'Summary')
    await expect(panel(page, 'summary').getByText('Shirt')).toBeVisible()
  })
})

test.describe('framing', () => {
  test('never boots inside a frame (e.g. a hidden sign-in iframe), so copies of the app can never nest', async ({ page }) => {
    await start(page)
    await expect(page.getByRole('tab', { name: 'Expenses' })).toBeVisible()
    await page.evaluate(() => {
      const f = document.createElement('iframe')
      f.src = '/?framed-test'
      f.id = 'probe'
      document.body.append(f)
      return new Promise((r) => f.addEventListener('load', r))
    })
    const frame = page.frameLocator('#probe')
    await page.waitForTimeout(1500)
    await expect(frame.locator('#root')).toBeEmpty()
  })
})

test.describe('PWA', () => {
  test('manifest, icons, service worker and reminder file are served', async ({ request }) => {
    const manifest = await (await request.get('/manifest.webmanifest')).json()
    expect(manifest).toMatchObject({ name: 'Daybook', short_name: 'Daybook', display: 'standalone', start_url: '/' })
    for (const icon of manifest.icons as { src: string; type: string }[]) {
      const res = await request.get(icon.src)
      expect(res.ok(), icon.src).toBe(true)
      expect(res.headers()['content-type']).toContain(icon.type.split('+')[0])
    }
    for (const path of ['/icons/apple-touch-icon.png', '/icons/favicon-32.png', '/sw.js']) {
      expect((await request.get(path)).ok(), path).toBe(true)
    }
    const ics = await (await request.get('/daybook-reminder.ics')).text()
    expect(ics).toContain('RRULE:FREQ=DAILY')
    expect(ics).toContain('DTSTART:20260101T230000')
    expect(ics).toContain('BEGIN:VALARM')
  })

  test('head tags for iOS', async ({ page }) => {
    await start(page, { signedIn: false })
    await expect(page.locator('link[rel="apple-touch-icon"]')).toHaveAttribute('href', '/icons/apple-touch-icon.png')
    await expect(page.locator('link[rel="manifest"]')).toHaveAttribute('href', '/manifest.webmanifest')
    await expect(page.locator('meta[name="viewport"]')).toHaveAttribute('content', /viewport-fit=cover/)
    await expect(page.locator('meta[name="apple-mobile-web-app-title"]')).toHaveAttribute('content', 'Daybook')
  })
})
