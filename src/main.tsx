import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import App from './App'
import { createMsalAuth, type Auth } from './services/auth'
import { configError as readConfigError } from './services/config'
import { configureGraph } from './services/graphClient'
import './index.css'

/** Inside a frame: a hidden sign-in iframe (or someone embedding the site). Daybook never runs there. */
const framed = (() => {
  try {
    return window.self !== window.top
  } catch {
    return true // cross-origin parent
  }
})()

async function start() {
  if (framed) return
  let auth: Auth
  let configError: string | null = null
  // The mock branch is statically removed from production builds.
  if (import.meta.env.DEV && import.meta.env.VITE_MOCK_GRAPH === 'true') {
    const { createMockAuth } = await import('./dev/mockAuth')
    const { setAutopays } = await import('./services/autopay')
    setAutopays([]) // keeps the fake workbook exactly as seeded
    auth = createMockAuth()
  } else {
    configError = readConfigError()
    auth = createMsalAuth()
    configureGraph({ getToken: auth.getToken })
  }

  createRoot(document.getElementById('root')!).render(
    <StrictMode>
      <App auth={auth} configError={configError} />
    </StrictMode>,
  )
}

void start()

// Installable PWA + instant shell loads. Production only, so development never serves stale code.
if (import.meta.env.PROD && !framed && 'serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('/sw.js').catch((e: unknown) => console.warn('[sw] registration failed', e))
  })
}
