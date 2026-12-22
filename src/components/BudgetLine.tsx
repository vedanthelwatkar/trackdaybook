import { useEffect, useState, type FormEvent } from 'react'
import { PencilSimple, Plus, X } from '@phosphor-icons/react'
import { useSubmit } from '../hooks/useSubmit'
import { monthLabel } from '../lib/dates'
import { formatAmountInput, formatINR, parseAmount } from '../lib/money'
import { loadBudget, setBudget, type BudgetStatus } from '../services/budget'
import { describeError, isGraphError } from '../services/graphClient'
import { ErrorNote, SubmitButton, textInputClass } from './ui'

/**
 * What's left of the month's budget, under the month's total, with a way to set or change it.
 * `month` is any day of the month on screen; `refreshKey` reloads it (an expense was added,
 * edited or deleted).
 */
export function BudgetLine({ month, refreshKey, onAuthLost }: { month: Date; refreshKey: unknown; onAuthLost: () => void }) {
  const label = monthLabel(month)
  const [loaded, setLoaded] = useState<{ label: string; status: BudgetStatus } | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [editing, setEditing] = useState(false)
  const [value, setValue] = useState('')
  const submit = useSubmit('budget', onAuthLost)

  useEffect(() => {
    let cancelled = false
    loadBudget(month).then(
      (status) => {
        if (cancelled) return
        setLoaded({ label: monthLabel(month), status })
        setError(null)
      },
      (e: unknown) => {
        if (cancelled) return
        if (isGraphError(e, 'auth')) onAuthLost()
        setError(describeError(e))
      },
    )
    return () => {
      cancelled = true
    }
  }, [month, refreshKey, onAuthLost])

  // Never another month's numbers while the picked month loads.
  const status = loaded?.label === label ? loaded.status : null
  if (!status) return error ? <ErrorNote message={`Couldn't read the budget. ${error}`} /> : null

  const { budget, used, left } = status
  const amount = parseAmount(value)
  const over = left !== null && left < 0

  const open = () => {
    setValue(budget === null ? '' : formatAmountInput(String(budget)))
    submit.clearError()
    setEditing(true)
  }
  const save = async (next: number | null) => {
    const saved = await submit.run(async () => {
      setLoaded({ label, status: await setBudget(next, month) })
    })
    if (saved) setEditing(false)
  }
  const onSubmit = (e: FormEvent) => {
    e.preventDefault()
    if (amount !== null) void save(amount)
  }

  if (editing) {
    return (
      <form onSubmit={onSubmit} noValidate aria-label="Monthly budget" className="animate-rise mt-3 space-y-3 rounded-2xl border border-line bg-card p-4">
        <div className="flex items-center justify-between">
          <label htmlFor="budget" className="eyebrow">
            Monthly budget
          </label>
          <button
            type="button"
            aria-label="Cancel changing the budget"
            onClick={() => setEditing(false)}
            className="grid size-8 place-items-center rounded-full text-muted transition-colors hover:text-ink"
          >
            <X size={15} weight="bold" aria-hidden />
          </button>
        </div>
        <input
          id="budget"
          name="budget"
          value={value}
          onChange={(e) => {
            setValue(formatAmountInput(e.target.value))
            submit.clearError()
          }}
          inputMode="decimal"
          placeholder="₹20,000"
          autoComplete="off"
          autoFocus
          className={`${textInputClass} tabular`}
        />
        <p className="text-xs text-muted">
          From {label} on, until you change it. Savings and subscriptions don't count towards it.
        </p>
        <div>
          <SubmitButton state={submit.state} label="Save budget" savedLabel="Saved to Excel" disabled={amount === null} />
          {submit.error && <ErrorNote message={submit.error} />}
        </div>
        {budget !== null && (
          <button
            type="button"
            disabled={submit.state !== 'idle'}
            onClick={() => void save(null)}
            className="h-9 w-full text-sm text-muted transition-colors hover:text-danger disabled:opacity-50"
          >
            Remove budget
          </button>
        )}
      </form>
    )
  }

  if (budget === null) {
    return (
      <button
        type="button"
        onClick={open}
        className="mt-3 flex h-10 items-center gap-2 rounded-full border border-line bg-card/60 px-4 text-sm text-ink-soft transition-colors hover:border-line-strong hover:text-ink"
      >
        <Plus size={15} weight="bold" aria-hidden />
        Set a monthly budget
      </button>
    )
  }

  return (
    <div className="border-b border-line py-3 text-sm" data-testid="budget">
      <div className="flex items-center justify-between gap-3">
        <span className="text-muted">{over ? 'Over budget by' : 'Left of budget'}</span>
        <span className="flex items-center gap-1">
          <span className={`font-medium tabular ${over ? 'text-danger' : ''}`}>{formatINR(Math.abs(left!))}</span>
          <button
            type="button"
            aria-label="Change the monthly budget"
            onClick={open}
            className="-my-2 -mr-2 grid size-9 shrink-0 place-items-center rounded-full text-faint transition-colors hover:bg-line/60 hover:text-ink active:scale-95"
          >
            <PencilSimple size={16} aria-hidden />
          </button>
        </span>
      </div>
      <div className="mt-2 h-1.5 overflow-hidden rounded-full bg-line" aria-hidden>
        <div className={`h-full rounded-full ${over ? 'bg-danger' : 'bg-accent'}`} style={{ width: `${Math.min(100, (used / budget) * 100)}%` }} />
      </div>
      <p className="mt-2 text-xs text-muted">
        {formatINR(used)} of {formatINR(budget)} used, without savings and subscriptions
      </p>
    </div>
  )
}
