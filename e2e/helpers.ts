import { expect, type Page } from '@playwright/test'

export type Cell = string | number | boolean
export type Sheets = Record<string, Cell[][]>

export const EXPENSE_HEADERS = ['Date', 'Food', 'Vehicle', 'Savings', 'Quick Commerce', 'Shopping', 'Travelling', 'Utilities', 'Other', 'Total', 'Details']
/** The columns once Daybook has written to a sheet (it adds the categories that came later). Keep in step with src/services/expenses.ts. */
const SAVED_HEADERS = ['Date', 'Food', 'Vehicle', 'Savings', 'Quick Commerce', 'Shopping', 'Travelling', 'Utilities', 'Subscriptions', 'Health', 'Casual', 'Other', 'Total', 'Details']
export const TOTAL = SAVED_HEADERS.indexOf('Total')
export const DETAILS = SAVED_HEADERS.indexOf('Details')

/** Opens the app. Storage is seeded once per test (reloads and reopened tabs keep their data). */
export async function start(page: Page, opts: { signedIn?: boolean; sheets?: Sheets; missingFile?: boolean } = {}) {
  const seed = opts.missingFile ? { missing: true } : opts.sheets ? { sheets: opts.sheets } : null
  await page.addInitScript(
    ([signedIn, seed]) => {
      if (localStorage.getItem('__seeded')) return
      localStorage.clear()
      localStorage.setItem('__seeded', '1')
      if (signedIn) localStorage.setItem('daybook:mock-signed-in', '1')
      if (seed) localStorage.setItem('daybook:mock-seed', JSON.stringify(seed))
    },
    [opts.signedIn ?? true, seed] as const,
  )
  await page.goto('/')
}

export const panel = (page: Page, tab: 'expenses' | 'study' | 'summary') => page.locator(`#panel-${tab}`)

/** The final (screen-reader) value of today's big number in a tab. */
export const todayTotal = (page: Page, tab: 'expenses' | 'study') =>
  panel(page, tab).getByTestId('today-total').locator('.sr-only')

export const monthTotal = (page: Page) => page.getByTestId('month-total').locator('.sr-only')

export async function openTab(page: Page, name: 'Expenses' | 'Study' | 'Summary') {
  await page.locator('body').click({ position: { x: 5, y: 5 } }) // dismiss the "keyboard" (blur) so the tab bar is back
  await page.getByRole('tab', { name }).click()
}

export async function fillExpense(page: Page, amount: string, category: string, item: string) {
  const p = panel(page, 'expenses')
  await p.getByRole('textbox', { name: 'Amount' }).fill(amount)
  await p.locator('label').filter({ hasText: new RegExp(`^${category}$`) }).click()
  await p.getByRole('textbox', { name: 'Where / What' }).fill(item)
}

export async function addExpense(page: Page, amount: string, category: string, item: string) {
  await fillExpense(page, amount, category, item)
  await panel(page, 'expenses').getByRole('button', { name: 'Add expense' }).click()
  await expect(panel(page, 'expenses').getByRole('button', { name: /Added to Excel/ })).toBeVisible()
}

export async function addSession(page: Page, topic: string, duration: string) {
  const p = panel(page, 'study')
  await p.getByRole('textbox', { name: 'Topic' }).fill(topic)
  await p.getByRole('textbox', { name: 'Duration' }).fill(duration)
  await p.getByRole('button', { name: 'Add session' }).click()
  await expect(p.getByRole('button', { name: /Added to Excel/ })).toBeVisible()
}

interface FakeControls {
  failNext(s: number): void
  loseNextWriteResponse(): void
  sheets(): Sheets | null
  setSheets(s: Sheets): void
}
type WithFake = { __daybookFake: FakeControls }

/** The OneDrive file's sheets, decoded from the .xlsx bytes the app uploaded. */
export const readSheets = (page: Page) => page.evaluate(() => (window as unknown as WithFake).__daybookFake.sheets()!)

/** Controls for the in-browser fake OneDrive (see src/dev/mockAuth.ts). */
export const fake = {
  /** Save the workbook "from Excel on another device". */
  setSheets: (page: Page, sheets: Sheets) => page.evaluate((s) => (window as unknown as WithFake).__daybookFake.setSheets(s), sheets),
  failNext: (page: Page, status: number) => page.evaluate((s) => (window as unknown as WithFake).__daybookFake.failNext(s), status),
  loseNextWriteResponse: (page: Page) => page.evaluate(() => (window as unknown as WithFake).__daybookFake.loseNextWriteResponse()),
}

export async function screenshot(page: Page, project: string, name: string, fullPage = false) {
  await page.screenshot({ path: `playwright-screens/${project}-${name}.png`, fullPage })
}
