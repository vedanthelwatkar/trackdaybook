import {
  CacheLookupPolicy,
  InteractionRequiredAuthError,
  PublicClientApplication,
  type AccountInfo,
  type AuthenticationResult,
} from '@azure/msal-browser'
import { GraphError } from './graphClient'

/** Delegated permission needed to download and replace MyTracker.xlsx in the user's OneDrive. */
const SCOPES = ['Files.ReadWrite']
/**
 * MSAL encrypts its localStorage cache with a key kept in a session cookie. iOS drops that cookie
 * whenever the home-screen app is closed or evicted, which silently wipes the sign-in several times
 * a day. Keep a copy of the key next to the cache and put the cookie back before MSAL starts.
 */
const ENCRYPTION_COOKIE = 'msal.cache.encryption'
const ENCRYPTION_BACKUP_KEY = 'daybook:msal-cache-key'

function readCookie(name: string): string {
  const prefix = `${encodeURIComponent(name)}=`
  const hit = document.cookie.split(';').map((c) => c.trim()).find((c) => c.startsWith(prefix))
  return hit ? decodeURIComponent(hit.slice(prefix.length)) : ''
}

function restoreEncryptionCookie() {
  try {
    const saved = localStorage.getItem(ENCRYPTION_BACKUP_KEY)
    if (saved && !readCookie(ENCRYPTION_COOKIE)) {
      // Same shape MSAL writes: a session cookie, Secure, SameSite=None.
      document.cookie = `${encodeURIComponent(ENCRYPTION_COOKIE)}=${encodeURIComponent(saved)};path=/;SameSite=None;Secure;`
    }
  } catch {
    /* no storage: MSAL just starts a fresh cache */
  }
}

function backUpEncryptionCookie() {
  try {
    const current = readCookie(ENCRYPTION_COOKIE)
    if (current) localStorage.setItem(ENCRYPTION_BACKUP_KEY, current)
  } catch {
    /* ignore */
  }
}

/** When the last automatic renewal redirect started, so a failed one can't loop. */
const RENEW_KEY = 'daybook:silent-renew-at'

export interface Auth {
  /** Completes a pending redirect (if any) and returns the remembered account. */
  init(): Promise<AccountInfo | null>
  signIn(): Promise<void>
  signOut(): Promise<void>
  /** Starts an interactive redirect to renew consent/session. */
  reconnect(): Promise<void>
  /**
   * Starts the reconnect redirect without asking, unless one was tried in the last few minutes
   * (so a failing sign-in can't loop). Returns false when the caller should show the banner instead.
   */
  reconnectAutomatically(): boolean
  getToken(): Promise<string>
}

/** When the last automatic reconnect started; guards against redirect loops. */
const AUTO_RECONNECT_KEY = 'daybook:auto-reconnect-at'
const AUTO_RECONNECT_GAP_MS = 10 * 60_000

function mayAutoReconnect(now = Date.now()): boolean {
  try {
    const last = Number(localStorage.getItem(AUTO_RECONNECT_KEY))
    if (last && now - last < AUTO_RECONNECT_GAP_MS) return false
    localStorage.setItem(AUTO_RECONNECT_KEY, String(now))
    return true
  } catch {
    return false
  }
}

export function createMsalAuth(): Auth {
  const tenant = import.meta.env.VITE_MSAL_TENANT || 'consumers'
  const msal = new PublicClientApplication({
    auth: {
      clientId: import.meta.env.VITE_MSAL_CLIENT_ID ?? '',
      authority: `https://login.microsoftonline.com/${tenant}`,
      redirectUri: import.meta.env.VITE_MSAL_REDIRECT_URI || window.location.origin,
    },
    // localStorage lets the session survive closing the tab / reopening the app.
    cache: { cacheLocation: 'localStorage' },
  })
  let initPromise: Promise<AccountInfo | null> | null = null
  let redirecting = false

  const account = () => msal.getActiveAccount() ?? msal.getAllAccounts()[0] ?? null

  const renewedRecently = () => {
    try {
      return Date.now() - (Number(sessionStorage.getItem(RENEW_KEY)) || 0) < 5 * 60_000
    } catch {
      return false
    }
  }

  /**
   * SPA refresh tokens expire after 24 hours, which Microsoft doesn't let apps change. When that has
   * happened, bounce through Microsoft with prompt=none: while its own sign-in cookie is alive
   * ("Stay signed in"), it comes straight back with fresh tokens and no screen to tap through.
   */
  async function renewIfExpired(acc: AccountInfo) {
    try {
      // Skip MSAL's hidden-iframe fallback: iOS blocks its cookies, so it would only add a delay.
      await msal.acquireTokenSilent({ scopes: SCOPES, account: acc, cacheLookupPolicy: CacheLookupPolicy.AccessTokenAndRefreshToken })
    } catch (e) {
      if (!(e instanceof InteractionRequiredAuthError)) return // offline etc.: getToken will report it
      if (renewedRecently()) return
      try {
        sessionStorage.setItem(RENEW_KEY, String(Date.now()))
      } catch {
        return // no storage, no loop guard: leave it to the reconnect banner
      }
      await msal.acquireTokenRedirect({ scopes: SCOPES, account: acc, prompt: 'none' })
      await new Promise(() => {}) // the page is navigating away
    }
  }

  return {
    // Memoised: React StrictMode runs effects twice, and a redirect response must be handled once.
    init: () =>
      (initPromise ??= (async () => {
        restoreEncryptionCookie()
        await msal.initialize()
        backUpEncryptionCookie()
        let result: AuthenticationResult | null = null
        try {
          result = await msal.handleRedirectPromise()
        } catch (e) {
          // Our silent renewal found no Microsoft session: fall through to the "sign in again" banner.
          if (!(e instanceof InteractionRequiredAuthError && renewedRecently())) throw e
        }
        const acc = result?.account ?? account()
        if (!acc) return null
        msal.setActiveAccount(acc)
        if (!result) await renewIfExpired(acc)
        return acc
      })()),
    signIn: () => msal.loginRedirect({ scopes: SCOPES, prompt: 'select_account' }),
    reconnect: () => msal.acquireTokenRedirect({ scopes: SCOPES, account: account() ?? undefined }),
    reconnectAutomatically() {
      if (redirecting) return true
      if (!mayAutoReconnect()) return false
      redirecting = true
      void msal.acquireTokenRedirect({ scopes: SCOPES, account: account() ?? undefined }).catch(() => {})
      return true
    },
    async signOut() {
      // Forget the session locally without navigating away to Microsoft's logout page.
      await msal.clearCache()
      msal.setActiveAccount(null)
    },
    async getToken() {
      const acc = account()
      if (!acc) throw new GraphError('auth', 'Not connected to Microsoft.')
      try {
        // Never fall back to MSAL's hidden-iframe renewal. That iframe loads this app's own URL, so a
        // whole second copy of Daybook boots inside it, fetches the workbook and can open an iframe of
        // its own; on iOS the renewal can't succeed anyway (third-party cookies are blocked), and the
        // nested copies pile up until Safari kills the page. When the refresh token can't be used,
        // the reconnect banner asks for one tap instead.
        const result = await msal.acquireTokenSilent({
          scopes: SCOPES,
          account: acc,
          cacheLookupPolicy: CacheLookupPolicy.AccessTokenAndRefreshToken,
        })
        return result.accessToken
      } catch (e) {
        if (e instanceof InteractionRequiredAuthError) {
          throw new GraphError('auth', 'Microsoft access expired. Sign in again to continue.')
        }
        throw new GraphError('network', "Couldn't refresh your Microsoft session. Check your connection.")
      }
    },
  }
}

/** Maps a redirect/login failure to a sentence for the connect screen. */
export function describeAuthError(e: unknown): string {
  const code = typeof e === 'object' && e && 'errorCode' in e ? String(e.errorCode) : ''
  const message = e instanceof Error ? e.message : ''
  if (code === 'access_denied' || code === 'consent_required' || /AADSTS65004|declined/i.test(message)) {
    return 'Permission was declined. Daybook needs access to your OneDrive files to keep your workbook.'
  }
  if (code === 'user_cancelled') return 'Sign-in was cancelled.'
  if (/network|fetch/i.test(code + message)) return "Couldn't reach Microsoft. Check your connection."
  return 'Sign-in failed. Please try again.'
}
