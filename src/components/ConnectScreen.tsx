import { useState } from 'react'
import { ArrowRight, CircleNotch } from '@phosphor-icons/react'
import { WORKBOOK_LABEL } from '../services/config'
import { LogoMark } from './Logo'
import { ErrorNote } from './ui'

interface Props {
  onConnect: () => Promise<void>
  error: string | null
  configError: string | null
}

export function ConnectScreen({ onConnect, error, configError }: Props) {
  const [pending, setPending] = useState(false)

  return (
    <main className="mx-auto flex min-h-dvh w-full max-w-md flex-col justify-between gap-14 px-6 pt-[max(3.5rem,env(safe-area-inset-top))] pb-[max(2.5rem,env(safe-area-inset-bottom))]">
      <div className="animate-rise">
        <LogoMark size={56} className="mb-8 rounded-[14px] shadow-[0_18px_40px_-18px_rgba(28,27,24,0.45)]" />
        <p className="eyebrow">A small daily log</p>
        <h1 className="mt-5 font-serif text-[clamp(4rem,22vw,6rem)] pb-[0.12em] leading-[0.9] tracking-[-0.04em]">
          Day<em className="text-accent">book</em>
        </h1>
      </div>

      <div className="animate-rise space-y-10 [animation-delay:90ms]">
        <ol className="space-y-5">
          {[
            ['What did you spend?', 'Amount, category, a word about it.'],
            ['What did you study?', 'Topic and how long.'],
          ].map(([q, a], i) => (
            <li key={q} className="flex gap-4">
              <span className="pt-1 font-mono text-xs text-muted tabular" aria-hidden>0{i + 1}</span>
              <div>
                <p className="font-serif text-[28px] leading-tight tracking-[-0.01em]">{q}</p>
                <p className="mt-1 text-sm text-muted">{a}</p>
              </div>
            </li>
          ))}
        </ol>

        <div>
          <p className="mb-4 text-sm leading-relaxed text-muted">
            Everything is written to <span className="font-mono text-[13px] text-ink-soft">{WORKBOOK_LABEL}</span> in your
            OneDrive — one row per day, one sheet per month. Nothing is stored anywhere else.
          </p>
          <button
            type="button"
            disabled={pending || configError !== null}
            onClick={async () => {
              setPending(true)
              try {
                await onConnect()
              } finally {
                setPending(false)
              }
            }}
            className="group flex h-14 w-full items-center justify-between rounded-xl bg-ink px-5 text-[15px] font-medium text-paper transition-[transform,background-color,opacity] duration-200 hover:bg-ink-soft active:scale-[0.985] disabled:cursor-not-allowed disabled:bg-line disabled:text-muted disabled:hover:bg-line disabled:active:scale-100"
          >
            <span className="flex items-center gap-3">
              <MicrosoftGlyph />
              Connect Microsoft
            </span>
            {pending ? (
              <CircleNotch size={18} weight="bold" className="animate-spin" aria-label="Connecting" />
            ) : (
              <ArrowRight size={18} weight="bold" className="transition-transform duration-200 group-hover:translate-x-0.5" aria-hidden />
            )}
          </button>
          {(configError || error) && <ErrorNote message={configError ?? error ?? ''} />}
        </div>
      </div>
    </main>
  )
}

function MicrosoftGlyph() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      <rect x="0" y="0" width="7.2" height="7.2" fill="currentColor" opacity="0.95" />
      <rect x="8.8" y="0" width="7.2" height="7.2" fill="currentColor" opacity="0.7" />
      <rect x="0" y="8.8" width="7.2" height="7.2" fill="currentColor" opacity="0.7" />
      <rect x="8.8" y="8.8" width="7.2" height="7.2" fill="currentColor" opacity="0.5" />
    </svg>
  )
}
