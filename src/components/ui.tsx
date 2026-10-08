import { useEffect, useRef, useState, type ReactNode } from 'react'
import { ArrowCounterClockwise, CalendarBlank, Check, CircleNotch, Trash, WarningCircle } from '@phosphor-icons/react'
import type { SubmitState } from '../hooks/useSubmit'
import { toLocalInput, whenLabel } from '../lib/dates'

const prefersReducedMotion = () => window.matchMedia('(prefers-reduced-motion: reduce)').matches

/** Tweens between values; screen readers get only the final value. */
export function AnimatedNumber({ value, format }: { value: number; format: (n: number) => string }) {
  const [shown, setShown] = useState(value)
  const from = useRef(value)

  useEffect(() => {
    const start = from.current
    if (start === value || prefersReducedMotion()) {
      from.current = value
      setShown(value)
      return
    }
    const t0 = performance.now()
    const duration = 650
    let raf = 0
    const tick = (t: number) => {
      const p = Math.min(1, (t - t0) / duration)
      const eased = 1 - Math.pow(1 - p, 3)
      const current = start + (value - start) * eased
      from.current = current
      setShown(p === 1 ? value : current)
      if (p < 1) raf = requestAnimationFrame(tick)
    }
    raf = requestAnimationFrame(tick)
    return () => cancelAnimationFrame(raf)
  }, [value])

  return (
    <>
      <span aria-hidden="true">{format(Math.round(shown * 100) / 100)}</span>
      <span className="sr-only">{format(value)}</span>
    </>
  )
}

export function TodayHeading({ date, word = 'Today', children }: { date: string; word?: string | null; children: ReactNode }) {
  return (
    <header className="animate-rise">
      <p className="eyebrow flex items-center gap-2">
        {word && (
          <>
            <span>{word}</span>
            <span className="size-[3px] rounded-full bg-faint" aria-hidden />
          </>
        )}
        <span className="tracking-[0.08em]">{date}</span>
      </p>
      {children}
    </header>
  )
}

/** "This month ……… ₹4,050": the running total for the current month's sheet. */
export function MonthTotal({ testId, status, label = 'This month', children }: {
  testId: string
  status: FigureStatus
  label?: string
  children: ReactNode
}) {
  return (
    <div className="mt-3 flex items-baseline justify-between border-y border-line py-3 text-sm">
      <span className="text-muted">{label}</span>
      <span className="font-medium tabular" data-testid={testId} aria-busy={status === 'loading'}>
        <Figure status={status}>{children}</Figure>
      </span>
    </div>
  )
}

/** Whether a number has come back from Excel yet. Until it has, never show a made-up ₹0. */
export type FigureStatus = 'loading' | 'unavailable' | 'ready'

function Figure({ status, children }: { status: FigureStatus; children: ReactNode }) {
  if (status === 'ready') return children
  if (status === 'unavailable') return <span aria-label="Not available">–</span>
  return (
    <>
      <Skeleton className="inline-block h-[0.8em] w-[3.2em] align-[-0.05em]" />
      <span className="sr-only">Loading</span>
    </>
  )
}

/** A soft placeholder shape shown while Excel data loads. */
export function Skeleton({ className = '' }: { className?: string }) {
  return <span aria-hidden className={`animate-pulse rounded-[0.2em] bg-line motion-reduce:animate-none ${className}`} />
}

/** Placeholder rows for Today's activity/sessions while loading. */
export function SkeletonRows() {
  return (
    <ul aria-hidden>
      {[0, 1].map((i) => (
        <li key={i} className="flex items-center justify-between gap-4 border-b border-line py-4 last:border-b-0">
          <div className="flex-1 space-y-2">
            <Skeleton className="block h-3.5 w-2/5" />
            <Skeleton className="block h-3 w-1/4" />
          </div>
          <Skeleton className="block h-5 w-14" />
        </li>
      ))}
    </ul>
  )
}

export function BigFigure({ label, children, status }: { label: string; children: ReactNode; status: FigureStatus }) {
  return (
    <div data-testid="today-total">
      <p
        className="font-serif text-[clamp(3.25rem,16vw,5.75rem)] leading-[0.95] tracking-[-0.035em] tabular"
        aria-live="polite"
        aria-busy={status === 'loading'}
      >
        <Figure status={status}>{children}</Figure>
      </p>
      <p className="mt-1.5 text-[15px] text-muted">{label}</p>
    </div>
  )
}

export function FieldLabel({ htmlFor, children, hint }: { htmlFor?: string; children: ReactNode; hint?: ReactNode }) {
  return (
    <div className="mb-2 flex items-baseline justify-between gap-3">
      {htmlFor ? (
        <label htmlFor={htmlFor} className="eyebrow">
          {children}
        </label>
      ) : (
        <span className="eyebrow">{children}</span>
      )}
      {hint}
    </div>
  )
}

/**
 * When the entry happened, as a small pill that fits in a field label's row. `value` is a
 * datetime-local string, or '' to follow the clock. Tapping opens the device's own date/time picker.
 */
export function WhenPill({ value, at, now, future, onChange }: {
  value: string
  /** The resolved time `value` stands for. */
  at: Date
  now: Date
  future: boolean
  onChange: (value: string) => void
}) {
  const inputRef = useRef<HTMLInputElement>(null)
  const custom = value !== ''
  return (
    <div className="flex min-w-0 items-center gap-0.5">
      {custom && (
        <button
          type="button"
          aria-label="Now"
          title="Back to now"
          onClick={() => onChange('')}
          className="animate-rise grid size-7 shrink-0 place-items-center rounded-full text-muted transition-colors hover:text-ink"
        >
          <ArrowCounterClockwise size={14} weight="bold" aria-hidden />
        </button>
      )}
      <label
        className={`relative flex h-7 cursor-pointer items-center gap-1.5 overflow-hidden rounded-full border px-2.5 text-xs whitespace-nowrap tabular transition-colors duration-200 focus-within:border-ink hover:border-line-strong ${
          future ? 'border-danger text-danger' : custom ? 'border-ink text-ink' : 'border-line text-ink-soft'
        }`}
      >
        <CalendarBlank size={13} aria-hidden />
        <span aria-hidden>{future ? 'In the future' : whenLabel(at, now)}</span>
        <input
          ref={inputRef}
          type="datetime-local"
          aria-label="Date and time"
          aria-invalid={future}
          value={toLocalInput(at)}
          max={toLocalInput(now)}
          onChange={(e) => onChange(e.target.value === toLocalInput(now) ? '' : e.target.value)}
          onClick={() => {
            try {
              inputRef.current?.showPicker() // desktop browsers otherwise need a click on the tiny calendar icon
            } catch {
              /* unsupported: the native control handles the tap itself */
            }
          }}
          // text-base: iOS zooms the page when focusing anything smaller than 16px. Width pinned
          // because iOS gives date inputs a minimum width that would poke out past the screen edge.
          className="absolute inset-0 size-full min-w-0 cursor-pointer appearance-none text-base opacity-0"
        />
      </label>
    </div>
  )
}

export const textInputClass =
  'w-full rounded-[10px] border border-line bg-paper/60 px-3.5 py-3 text-base text-ink transition-colors duration-200 hover:border-line-strong focus:border-ink focus:bg-card focus:outline-none'

export function SubmitButton({ state, label, disabled, savedLabel = 'Added to Excel' }: {
  state: SubmitState
  label: string
  disabled?: boolean
  savedLabel?: string
}) {
  // While saving, and during the brief "Added" confirmation, the button is inert but fully opaque.
  const inert = state !== 'idle'
  return (
    <>
    <button
      type="submit"
      disabled={inert || disabled}
      className={`relative flex h-13 w-full items-center justify-center gap-2 overflow-hidden rounded-xl text-[15px] font-medium transition-[transform,background-color,color] duration-200 ease-out-soft ${
        inert
          ? 'cursor-default bg-ink text-paper'
          : disabled
            ? 'cursor-not-allowed bg-line text-muted'
            : 'bg-ink text-paper hover:bg-ink-soft active:scale-[0.985]'
      }`}
    >
      {state === 'saving' && (
        <>
          <CircleNotch size={18} weight="bold" className="animate-spin" aria-hidden />
          Saving to Excel…
        </>
      )}
      {state === 'saved' && (
        <>
          <span className="animate-pop grid size-5 place-items-center rounded-full bg-accent text-paper">
            <Check size={12} weight="bold" aria-hidden />
          </span>
          {savedLabel}
        </>
      )}
      {state === 'idle' && label}
    </button>
    {/* Announces progress without relying on the button's changing label. */}
    <span className="sr-only" role="status">
      {state === 'saving' ? 'Saving to Excel' : state === 'saved' ? savedLabel : ''}
    </span>
    </>
  )
}

export function ErrorNote({ message, action }: { message: string; action?: ReactNode }) {
  return (
    <div role="alert" className="animate-rise mt-3 flex gap-2.5 rounded-[10px] bg-danger-soft px-3.5 py-3 text-sm text-danger">
      <WarningCircle size={18} weight="bold" className="mt-px shrink-0" aria-hidden />
      <div className="min-w-0 flex-1">
        <p className="leading-snug">{message}</p>
        {action}
      </div>
    </div>
  )
}

export function Card({ children, className = '' }: { children: ReactNode; className?: string }) {
  return (
    <div className={`rounded-2xl border border-line bg-card p-4 shadow-[0_1px_0_rgba(28,27,24,0.02),0_12px_32px_-18px_rgba(28,27,24,0.08)] sm:p-6 ${className}`}>
      {children}
    </div>
  )
}

export function SectionTitle({ children, aside }: { children: ReactNode; aside?: ReactNode }) {
  return (
    <div className="mb-1 flex items-baseline justify-between border-b border-line pb-3">
      <h2 className="font-serif text-[26px] leading-none tracking-[-0.01em]">{children}</h2>
      {aside && <span className="font-mono text-xs text-muted tabular">{aside}</span>}
    </div>
  )
}

export function EmptyState({ icon, title, body }: { icon: ReactNode; title: string; body: string }) {
  return (
    <div className="animate-rise flex flex-col items-center px-6 py-9 text-center">
      <div className="mb-4 grid size-11 place-items-center rounded-full border border-dashed border-line-strong text-faint">
        {icon}
      </div>
      <p className="font-serif text-[22px] leading-tight text-ink-soft">{title}</p>
      <p className="mt-1.5 max-w-[16rem] text-sm leading-relaxed text-muted">{body}</p>
    </div>
  )
}

export function LoadError({ message, onRetry }: { message: string; onRetry: () => void }) {
  return (
    <ErrorNote
      message={message}
      action={
        <button type="button" onClick={onRetry} className="mt-1.5 font-medium underline underline-offset-4">
          Try again
        </button>
      }
    />
  )
}

/**
 * Two taps to delete: the bin turns into a red "Delete" for a few seconds, and only that
 * second tap removes the entry, so a stray tap while scrolling never loses anything.
 */
export function DeleteButton({ label, onDelete }: { label: string; onDelete: () => Promise<boolean> }) {
  const [state, setState] = useState<'idle' | 'confirm' | 'deleting'>('idle')

  useEffect(() => {
    if (state !== 'confirm') return
    const t = setTimeout(() => setState('idle'), 4000)
    return () => clearTimeout(t)
  }, [state])

  if (state === 'idle') {
    return (
      <button
        type="button"
        aria-label={`Delete ${label}`}
        onClick={() => setState('confirm')}
        className="-mr-2 grid size-9 shrink-0 place-items-center rounded-full text-faint transition-colors hover:bg-line/60 hover:text-danger active:scale-95"
      >
        <Trash size={17} aria-hidden />
      </button>
    )
  }
  return (
    <button
      type="button"
      aria-label={state === 'deleting' ? `Deleting ${label}` : `Confirm delete ${label}`}
      disabled={state === 'deleting'}
      onClick={async () => {
        setState('deleting')
        if (!(await onDelete())) setState('idle')
      }}
      onBlur={() => state === 'confirm' && setState('idle')}
      autoFocus
      className="animate-pop flex h-8 shrink-0 items-center gap-1.5 rounded-full bg-danger px-3 text-[13px] font-medium text-paper disabled:opacity-70"
    >
      {state === 'deleting' ? <CircleNotch size={14} weight="bold" className="animate-spin" aria-hidden /> : <Trash size={14} weight="bold" aria-hidden />}
      Delete
    </button>
  )
}
