import { useRef } from 'react'
import { Check, Plus, UsersThree, X } from '@phosphor-icons/react'
import { formatAmountInput, formatINR } from '../lib/money'
import { cleanNames } from '../services/expenses'
import type { Person, SplitDraft, SplitPlan } from '../lib/split'

export interface SplitPatch {
  splitOn?: boolean
  splitEqual?: boolean
  split?: Person[]
  splitName?: string
  splitMine?: string
}

interface Props {
  draft: SplitDraft
  plan: SplitPlan
  amount: number | null
  onChange: (patch: SplitPatch) => void
}

const shareInputClass =
  'h-9 w-28 shrink-0 rounded-[10px] border border-line bg-paper/60 px-3 text-right text-base text-ink tabular transition-colors hover:border-line-strong focus:border-ink focus:outline-none'

/** "Paid for others too": who it's split with, equally or by amount, and what you'll get back. */
export function SplitField({ draft, plan, amount, onChange }: Props) {
  const inputRef = useRef<HTMLInputElement>(null)
  const { people, pending } = draft

  if (!draft.on) {
    return (
      <button
        type="button"
        onClick={() => {
          onChange({ splitOn: true, splitEqual: true })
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
    // Not split equally: a new person's share starts blank, to be typed in.
    onChange({ split: cleanNames([...people, { name: pending, repaid: false, ...(draft.equal ? {} : { share: '' }) }]), splitName: '' })
    inputRef.current?.focus()
  }
  const setEqual = (equal: boolean) => {
    if (equal) return onChange({ splitEqual: true })
    // Start from the equal shares, so only the ones that differ need changing.
    const each = plan.each
    onChange({
      splitEqual: false,
      split: cleanNames([...people, { name: pending, repaid: false }]).map((p) => ({ ...p, share: each === null ? '' : formatAmountInput(String(each)) })),
      splitName: '',
      splitMine: '',
    })
  }
  const setShare = (p: Person, share: string) => onChange({ split: people.map((x) => (x === p ? { ...x, share: formatAmountInput(share) } : x)) })
  const remove = (p: Person) => onChange({ split: people.filter((x) => x !== p) })

  const count = plan.people.length
  const summary =
    plan.issue ??
    (count === 0
      ? 'Add the people you paid for.'
      : amount === null
        ? `${count + 1} people, you included. Enter the amount to see the shares.`
        : draft.equal
          ? `${count + 1} people · ${formatINR(plan.each ?? 0)} each · ${plan.back > 0 ? `${formatINR(plan.back)} to get back` : 'all paid back'}`
          : `You ${formatINR(plan.mine ?? 0)} · ${plan.back > 0 ? `${formatINR(plan.back)} to get back` : 'all paid back'}`)

  return (
    <fieldset className="animate-rise min-w-0 rounded-xl border border-line p-3">
      <div className="mb-2 flex items-center justify-between gap-3">
        <legend className="eyebrow flex items-center gap-1.5">
          <UsersThree size={14} aria-hidden />
          Split with
        </legend>
        <button
          type="button"
          onClick={() => onChange({ splitOn: false, split: [], splitName: '', splitMine: '', splitEqual: true })}
          className="flex h-7 items-center gap-1 rounded-full px-2 text-[13px] text-muted transition-colors hover:text-ink"
        >
          <X size={12} weight="bold" aria-hidden />
          No split
        </button>
      </div>

      {draft.equal
        ? people.length > 0 && (
            <ul className="mb-2 flex flex-wrap gap-1.5" aria-label="Split with">
              {people.map((p) => (
                <li key={p.name} className="flex h-8 items-center gap-1 rounded-full bg-paper pr-1 pl-3 text-[13px] text-ink">
                  {p.repaid && <Check size={12} weight="bold" className="text-accent" aria-label="paid back" />}
                  {p.name}
                  <button
                    type="button"
                    aria-label={`Remove ${p.name}`}
                    onClick={() => remove(p)}
                    className="grid size-6 place-items-center rounded-full text-faint transition-colors hover:text-ink"
                  >
                    <X size={11} weight="bold" aria-hidden />
                  </button>
                </li>
              ))}
            </ul>
          )
        : (
            <ul className="mb-2 space-y-1.5" aria-label="Split with">
              <li className="flex items-center gap-2">
                <span className="min-w-0 flex-1 truncate pl-1 text-sm text-ink">You</span>
                <input
                  aria-label="Your share"
                  inputMode="decimal"
                  autoComplete="off"
                  value={draft.mine}
                  onChange={(e) => onChange({ splitMine: formatAmountInput(e.target.value) })}
                  placeholder={plan.mine !== null && !draft.mine ? formatAmountInput(String(plan.mine)) || '0' : '₹0'}
                  className={shareInputClass}
                />
                <span className="size-7 shrink-0" aria-hidden />
              </li>
              {people.map((p) => (
                <li key={p.name} className="flex items-center gap-2">
                  <span className="flex min-w-0 flex-1 items-center gap-1 truncate pl-1 text-sm text-ink">
                    {p.repaid && <Check size={12} weight="bold" className="shrink-0 text-accent" aria-label="paid back" />}
                    <span className="truncate">{p.name}</span>
                  </span>
                  <input
                    aria-label={`${p.name}’s share`}
                    inputMode="decimal"
                    autoComplete="off"
                    value={p.share ?? ''}
                    onChange={(e) => setShare(p, e.target.value)}
                    placeholder="₹0"
                    className={shareInputClass}
                  />
                  <button
                    type="button"
                    aria-label={`Remove ${p.name}`}
                    onClick={() => remove(p)}
                    className="grid size-7 shrink-0 place-items-center rounded-full text-faint transition-colors hover:text-ink"
                  >
                    <X size={12} weight="bold" aria-hidden />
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

      <label className="mt-3 flex w-fit cursor-pointer items-center gap-2 text-sm text-ink-soft select-none">
        <input type="checkbox" checked={draft.equal} onChange={(e) => setEqual(e.target.checked)} className="size-4 accent-[var(--color-ink)]" />
        Split equally
      </label>

      <p className={`mt-2 text-xs ${plan.issue ? 'text-danger' : 'text-muted'}`} aria-live="polite">
        {summary}
      </p>
    </fieldset>
  )
}
