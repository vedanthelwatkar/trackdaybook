import type { AccountInfo } from '@azure/msal-browser'
import type { Auth } from '../services/auth'
import { setFileTarget } from '../services/config'
import { configureGraph } from '../services/graphClient'
import { createFakeGraph, type FakeState } from './fakeGraph'
import { base64ToSheets, sheetsToBase64, type Sheets } from './xlsxFixtures'

const STATE_KEY = 'daybook:mock-drive'
const SIGNED_IN_KEY = 'daybook:mock-signed-in'
/** Tests put `{ sheets }` (or `{ missing: true }`) here before the app loads. */
const SEED_KEY = 'daybook:mock-seed'

function load(): FakeState {
  const seed = localStorage.getItem(SEED_KEY)
  if (seed !== null) {
    localStorage.removeItem(SEED_KEY)
    const parsed = JSON.parse(seed) as { sheets?: Sheets; missing?: boolean }
    return parsed.missing ? { file: null } : { file: { name: 'MyTracker.xlsx', eTag: '"{SEED},1"', base64: sheetsToBase64(parsed.sheets ?? {}) } }
  }
  try {
    const saved = JSON.parse(localStorage.getItem(STATE_KEY) ?? '') as FakeState
    if (saved.file) return saved
  } catch {
    /* first run */
  }
  // Like a freshly created MyTracker.xlsx: one empty sheet.
  return { file: { name: 'MyTracker.xlsx', eTag: '"{NEW},1"', base64: sheetsToBase64({}) } }
}

/** Dev-only: fake sign-in + fake OneDrive file persisted to localStorage, so the UI can be exercised offline. */
export function createMockAuth(): Auth {
  const state = load()
  localStorage.setItem(STATE_KEY, JSON.stringify(state))
  const fake = createFakeGraph(state, (s) => localStorage.setItem(STATE_KEY, JSON.stringify(s)), { latencyMs: 450 })
  setFileTarget({ driveId: 'FAKEDRIVE', itemId: 'fake-item' })
  const account = { username: 'you@example.com', name: 'Mock user' } as AccountInfo
  const signedIn = () => localStorage.getItem(SIGNED_IN_KEY) === '1'

  // Lets a test fail the very first request after a (re)load: localStorage 'daybook:mock-fail-next' = status.
  const failFirst = localStorage.getItem('daybook:mock-fail-next')
  if (failFirst !== null) {
    localStorage.removeItem('daybook:mock-fail-next')
    fake.failNext(Number(failFirst))
  }

  // Console / test controls, e.g. __daybookFake.failNext(0) or __daybookFake.sheets().
  ;(window as unknown as { __daybookFake: unknown }).__daybookFake = {
    failNext: fake.failNext,
    loseNextWriteResponse: fake.loseNextWriteResponse,
    sheets: () => (fake.state.file ? base64ToSheets(fake.state.file.base64) : null),
    /** Simulates saving the workbook from Excel on another device. */
    setSheets: (sheets: Sheets) => fake.replaceContent(sheetsToBase64(sheets)),
  }

  const auth: Auth = {
    init: async () => (signedIn() ? account : null),
    signIn: async () => {
      localStorage.setItem(SIGNED_IN_KEY, '1')
      location.reload()
    },
    reconnect: async () => location.reload(),
    reconnectAutomatically: () => false, // keeps the expiry banner testable
    signOut: async () => localStorage.removeItem(SIGNED_IN_KEY),
    getToken: async () => 'mock-token',
  }
  configureGraph({ getToken: auth.getToken, fetcher: fake.fetch })
  return auth
}
