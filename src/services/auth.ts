import {
  InteractionRequiredAuthError,
  PublicClientApplication,
  type AccountInfo,
} from '@azure/msal-browser'
import { GraphError } from './graphClient'

/** Delegated permission needed to download and replace MyTracker.xlsx in the user's OneDrive. */
const SCOPES = ['Files.ReadWrite']

export interface Auth {
  /** Completes a pending redirect (if any) and returns the remembered account. */
  init(): Promise<AccountInfo | null>
  signIn(): Promise<void>
  signOut(): Promise<void>
  /** Starts an interactive redirect to renew consent/session. */
  reconnect(): Promise<void>
  getToken(): Promise<string>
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

  const account = () => msal.getActiveAccount() ?? msal.getAllAccounts()[0] ?? null

  return {
    // Memoised: React StrictMode runs effects twice, and a redirect response must be handled once.
    init: () =>
      (initPromise ??= (async () => {
        await msal.initialize()
        const result = await msal.handleRedirectPromise()
        const acc = result?.account ?? account()
        if (acc) msal.setActiveAccount(acc)
        return acc
      })()),
    signIn: () => msal.loginRedirect({ scopes: SCOPES, prompt: 'select_account' }),
    reconnect: () => msal.acquireTokenRedirect({ scopes: SCOPES, account: account() ?? undefined }),
    async signOut() {
      // Forget the session locally without navigating away to Microsoft's logout page.
      await msal.clearCache()
      msal.setActiveAccount(null)
    },
    async getToken() {
      const acc = account()
      if (!acc) throw new GraphError('auth', 'Not connected to Microsoft.')
      try {
        const result = await msal.acquireTokenSilent({ scopes: SCOPES, account: acc })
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
