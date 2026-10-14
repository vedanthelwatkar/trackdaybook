import { useRef } from 'react'
import { Check, Plus, UsersThree, X } from '@phosphor-icons/react'
import { formatINR } from '../lib/money'
import { cleanNames, equalShare } from '../services/expenses'

export interface Person {
  name: string
  repaid: boolean
}

interface Props {
  on: boolean
  people: Person[]
  /** The name being typed, not added yet (it's included when the expense is saved). */
  pending: string
  amount: number | null
  onChange: (patch: { splitOn?: boolean; split?: Person[]; splitName?: string }) => void
}

/** "Paid for others too": who it's split with, equally, and what you'll get back. */
export function SplitField({ on, people, pending, amount, onChange }: Props) {
  const inputRef = useRef<HTMLInputElement>(null)

  if (!on) {
    return (
      <button
        type="button"
        onClick={() => {
          onChange({ splitOn: true })
          requestAnimationFrame(() => inputRef.current?.focus())
        }}
        className="flex h-8 items-center gap-1.5 rounded-full border border-line px-3 text-[13px] text-ink-soft transition-colors hover:border-line-strong hover:text-ink active:scale-95"
      >
        <UsersThree size={15} aria-hidden />
        Split with others
      </button>
    )
  }

  const add = () => {
    const next = cleanNames([...people, { name: pending, repaid: false }])
    onChange({ split: next, splitName: '' })
    inputRef.current?.focus()
  }
  const all = cleanNames([...people, { name: pending, repaid: false }])
  const share = amount !== null && all.length > 0 ? equalShare(amount, all.length) : null
  const back = share === null ? 0 : all.filter((p) => !p.repaid).length * share

  return (
    <fieldset className="animate-rise min-w-0 rounded-xl border border-line p-3">
      <div className="mb-2 flex items-center justify-between gap-3">
        <legend className="eyebrow flex items-center gap-1.5">
          <UsersThree size={14} aria-hidden />
          Split with
        </legend>
        <button
          type="button"
          onClick={() => onChange({ splitOn: false, split: [], splitName: '' })}
          className="flex h-7 items-center gap-1 rounded-full px-2 text-[13px] text-muted transition-colors hover:text-ink"
        >
          <X size={12} weight="bold" aria-hidden />
          No split
        </button>
      </div>

      {people.length > 0 && (
        <ul className="mb-2 flex flex-wrap gap-1.5" aria-label="Split with">
          {people.map((p) => (
            <li key={p.name} className="flex h-8 items-center gap-1 rounded-full bg-paper pr-1 pl-3 text-[13px] text-ink">
              {p.repaid && <Check size={12} weight="bold" className="text-accent" aria-label="paid back" />}
              {p.name}
              <button
                type="button"
                aria-label={`Remove ${p.name}`}
                onClick={() => onChange({ split: people.filter((x) => x !== p) })}
                className="grid size-6 place-items-center rounded-full text-faint transition-colors hover:text-ink"
              >
                <X size={11} weight="bold" aria-hidden />
              </button>
            </li>
          ))}
        </ul>
      )}

      <div className="flex gap-2">
        <input
          ref={inputRef}
          aria-label="Name of someone you paid for"
          value={pending}
          onChange={(e) => onChange({ splitName: e.target.value })}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault()
              if (pending.trim()) add()
            }
          }}
          placeholder="Add a name"
          maxLength={40}
          autoComplete="off"
          autoCapitalize="words"
          enterKeyHint="enter"
          className="h-10 min-w-0 flex-1 rounded-[10px] border border-line bg-paper/60 px-3 text-base text-ink transition-colors hover:border-line-strong focus:border-ink focus:outline-none"
        />
        <button
          type="button"
          onClick={add}
          disabled={!pending.trim()}
          className="flex h-10 shrink-0 items-center gap-1 rounded-[10px] border border-line px-3 text-sm text-ink-soft transition-colors hover:border-line-strong hover:text-ink disabled:opacity-40"
        >
          <Plus size={14} weight="bold" aria-hidden />
          Add
        </button>
      </div>

      <p className="mt-2 text-xs text-muted" aria-live="polite">
        {all.length === 0
          ? 'Add the people you paid for. It’s split equally, you included.'
          : share === null
            ? `${all.length + 1} people, you included. Enter the amount to see each share.`
            : `${all.length + 1} people · ${formatINR(share)} each · ${back > 0 ? `${formatINR(back)} to get back` : 'all paid back'}`}
      </p>
    </fieldset>
  )
}
