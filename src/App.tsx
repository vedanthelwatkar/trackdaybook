import { useCallback, useEffect, useRef, useState, type KeyboardEvent as ReactKeyboardEvent } from 'react'
import { BookOpenText, ChartPieSlice, CircleNotch, Moon, Sun, Wallet } from '@phosphor-icons/react'
import type { AccountInfo } from '@azure/msal-browser'
import { ConnectScreen } from './components/ConnectScreen'
import { LogoMark } from './components/Logo'
import { ExpensesView } from './components/ExpensesView'
import { StudyView } from './components/StudyView'
import { SummaryView } from './components/SummaryView'
import { useToday } from './hooks/useToday'
import { applyTheme, currentTheme, type Theme } from './lib/theme'
import { describeAuthError, type Auth } from './services/auth'
import { forgetWorkbook } from './services/workbook'

type Tab = 'expenses' | 'study' | 'summary'
const TABS: { id: Tab; label: string; Icon: typeof Wallet }[] = [
  { id: 'expenses', label: 'Expenses', Icon: Wallet },
  { id: 'study', label: 'Study', Icon: BookOpenText },
  { id: 'summary', label: 'Summary', Icon: ChartPieSlice },
]

export default function App({ auth, configError }: { auth: Auth; configError: string | null }) {
  const [account, setAccount] = useState<AccountInfo | null | undefined>(undefined)
  const [authError, setAuthError] = useState<string | null>(null)
  const [sessionExpired, setSessionExpired] = useState(false)

  useEffect(() => {
    auth.init().then(setAccount, (e: unknown) => {
      setAuthError(describeAuthError(e))
      setAccount(null)
    })
  }, [auth])

  const onAuthLost = useCallback(() => {
    if (!auth.reconnectAutomatically()) setSessionExpired(true)
  }, [auth])

  if (account === undefined) {
    return (
      <div className="grid min-h-dvh place-items-center text-faint" role="status">
        <CircleNotch size={22} className="animate-spin" aria-label="Loading" />
      </div>
    )
  }

  if (!account) {
    return (
      <ConnectScreen
        configError={configError}
        error={authError}
        onConnect={async () => {
          setAuthError(null)
          try {
            await auth.signIn()
          } catch (e) {
            setAuthError(describeAuthError(e))
          }
        }}
      />
    )
  }

  return (
    <Shell
      account={account}
      sessionExpired={sessionExpired}
      onAuthLost={onAuthLost}
      onReconnect={() => auth.reconnect().catch((e: unknown) => setAuthError(describeAuthError(e)))}
      onSignOut={async () => {
        await auth.signOut()
        forgetWorkbook() // the next account may have a different OneDrive; workbook data itself is untouched
        setAccount(null)
        setSessionExpired(false)
      }}
    />
  )
}

interface ShellProps {
  account: AccountInfo
  sessionExpired: boolean
  onAuthLost: () => void
  onReconnect: () => void
  onSignOut: () => Promise<void>
}

function Shell({ account, sessionExpired, onAuthLost, onReconnect, onSignOut }: ShellProps) {
  const [tab, setTab] = useState<Tab>('expenses')
  // Which panel should move focus into its first field. Set on first open and on click/tap,
  // not when arrowing through the tabs, where focus must stay on the tab list.
  const [focusRequest, setFocusRequest] = useState<{ tab: Tab; n: number }>({
    tab: 'expenses',
    n: 1,
  })
  const day = useToday()
  const tabRefs = useRef<Record<Tab, HTMLButtonElement | null>>({
    expenses: null,
    study: null,
    summary: null,
  })

  // Arrow keys move between tabs (WAI-ARIA tabs pattern).
  const onTabKey = (e: ReactKeyboardEvent) => {
    if (e.key !== 'ArrowLeft' && e.key !== 'ArrowRight') return
    const i = TABS.findIndex((t) => t.id === tab)
    const next = TABS[(i + (e.key === 'ArrowRight' ? 1 : TABS.length - 1)) % TABS.length]!.id
    setTab(next)
    tabRefs.current[next]?.focus()
  }

  return (
    <div className="min-h-dvh">
      <div className="mx-auto w-full max-w-md px-5 pt-[max(1rem,env(safe-area-inset-top))] pb-36 sm:max-w-lg sm:px-8 sm:pt-10">
        <TopBar account={account} expired={sessionExpired} onSignOut={onSignOut} />

        {sessionExpired && (
          <div
            role="alert"
            className="animate-rise mb-6 flex items-center justify-between gap-3 rounded-xl border border-line bg-card px-4 py-3 text-sm"
          >
            <span className="text-ink-soft">Your Microsoft session expired.</span>
            <button type="button" onClick={onReconnect} className="shrink-0 font-medium text-accent underline underline-offset-4">
              Reconnect
            </button>
          </div>
        )}

        <main>
          {TABS.map(({ id }) => (
            <section key={id} id={`panel-${id}`} role="tabpanel" aria-labelledby={`tab-${id}`} hidden={tab !== id} className="animate-rise">
              {id === 'expenses' ? (
                <ExpensesView
                  focusToken={focusRequest.tab === id ? focusRequest.n : 0}
                  day={day}
                  onAuthLost={onAuthLost}
                />
              ) : id === 'summary' ? (
                <SummaryView active={tab === 'summary'} onAuthLost={onAuthLost} />
              ) : (
                <StudyView
                  focusToken={focusRequest.tab === id ? focusRequest.n : 0}
                  day={day}
                  onAuthLost={onAuthLost}
                />
              )}
            </section>
          ))}
        </main>
      </div>

      <nav
        className="tab-bar fixed inset-x-0 bottom-0 z-20 px-5 pb-[max(1rem,env(safe-area-inset-bottom))] transition-[transform,opacity] duration-300 ease-out-soft"
        aria-label="Sections"
      >
        <div
          role="tablist"
          aria-label="Daybook"
          onKeyDown={onTabKey}
          className="relative mx-auto grid max-w-[22rem] grid-cols-3 rounded-2xl border border-line bg-card/85 p-1.5 shadow-[0_18px_40px_-20px_rgba(28,27,24,0.25)] backdrop-blur-md"
        >
          <span
            aria-hidden
            className="absolute top-1.5 bottom-1.5 left-1.5 w-[calc((100%-0.75rem)/3)] rounded-xl bg-ink transition-transform duration-400 ease-out-soft"
            style={{ transform: `translateX(${TABS.findIndex((t) => t.id === tab) * 100}%)` }}
          />
          {TABS.map(({ id, label, Icon }) => (
            <button
              key={id}
              ref={(el) => {
                tabRefs.current[id] = el
              }}
              id={`tab-${id}`}
              type="button"
              role="tab"
              aria-selected={tab === id}
              aria-controls={`panel-${id}`}
              tabIndex={tab === id ? 0 : -1}
              onClick={() => {
                setTab(id)
                setFocusRequest((r) => ({ tab: id, n: r.n + 1 }))
              }}
              className={`relative z-10 flex h-11 items-center justify-center gap-1.5 rounded-xl text-[13px] font-medium min-[360px]:text-sm transition-colors duration-300 ${tab === id ? 'text-paper' : 'text-muted hover:text-ink'}`}
            >
              <Icon size={17} weight={tab === id ? 'fill' : 'regular'} aria-hidden />
              {label}
            </button>
          ))}
        </div>
      </nav>
    </div>
  )
}

function TopBar({ account, expired, onSignOut }: { account: AccountInfo; expired: boolean; onSignOut: () => Promise<void> }) {
  const [open, setOpen] = useState(false)
  const ref = useRef<HTMLDivElement>(null)

  useEffect(() => {
    if (!open) return
    const close = (e: Event) => {
      if (e instanceof KeyboardEvent ? e.key === 'Escape' : !ref.current?.contains(e.target as Node)) setOpen(false)
    }
    document.addEventListener('pointerdown', close)
    document.addEventListener('keydown', close)
    return () => {
      document.removeEventListener('pointerdown', close)
      document.removeEventListener('keydown', close)
    }
  }, [open])

  return (
    <div className="mb-5 flex items-center justify-between">
      <p className="flex items-center gap-2.5 font-serif text-2xl tracking-[-0.02em]">
        <LogoMark size={26} />
        <span>
          Day<em className="text-accent">book</em>
        </span>
      </p>
      <div className="flex items-center gap-2">
        <ThemeToggle />
        <div ref={ref} className="relative">
          <button
            type="button"
            aria-expanded={open}
            aria-haspopup="true"
            onClick={() => setOpen((o) => !o)}
            className="flex h-9 items-center gap-2 rounded-full border border-line bg-card/60 pr-3.5 pl-3 text-xs text-ink-soft transition-colors hover:border-line-strong active:scale-[0.97]"
          >
            <span className={`size-1.5 rounded-full ${expired ? 'bg-danger' : 'bg-[#4f8a5b]'}`} aria-hidden />
            {expired ? 'Disconnected' : 'Connected'}
          </button>
          {open && (
            <div className="animate-rise absolute top-full right-0 z-30 mt-2 w-64 rounded-xl border border-line bg-card p-1.5 shadow-[0_18px_40px_-20px_rgba(28,27,24,0.3)]">
              <p className="truncate px-3 pt-2 pb-2.5 text-xs text-muted">{account.username || account.name}</p>
              <a href="/daybook-reminder.ics" className="block rounded-lg px-3 py-2.5 text-sm text-ink transition-colors hover:bg-paper">
                Add 11 PM reminder to Calendar
              </a>
              <button
                type="button"
                onClick={() => void onSignOut()}
                className="w-full rounded-lg px-3 py-2.5 text-left text-sm text-ink transition-colors hover:bg-paper"
              >
                Disconnect Microsoft
              </button>
            </div>
          )}
        </div>
      </div>
    </div>
  )
}

function ThemeToggle() {
  const [theme, setTheme] = useState<Theme>(currentTheme)
  const dark = theme === 'dark'
  return (
    <button
      type="button"
      aria-label="Dark mode"
      aria-pressed={dark}
      onClick={() => {
        const next = dark ? 'light' : 'dark'
        applyTheme(next)
        setTheme(next)
      }}
      className="grid size-9 place-items-center rounded-full border border-line bg-card/60 text-ink-soft transition-colors hover:border-line-strong active:scale-[0.95]"
    >
      {dark ? <Sun size={16} weight="bold" aria-hidden /> : <Moon size={16} weight="bold" aria-hidden />}
    </button>
  )
}
