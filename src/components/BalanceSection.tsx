import { useEffect, useState, type FormEvent } from 'react'
import { Check, PencilSimple, Wallet, X } from '@phosphor-icons/react'
import { useSubmit } from '../hooks/useSubmit'
import { monthLabel } from '../lib/dates'
import { formatAmountInput, formatINR, parseAmount, roundMoney } from '../lib/money'
import { describeError, isGraphError } from '../services/graphClient'
import {
  balanceIn,
  balanceMonthFor,
  isLastDayOfMonth,
  loadBalances,
  removeBalance,
  setBalance,
  type MonthBalance,
} from '../services/balance'
import { DeleteButton, ErrorNote, SubmitButton, textInputClass } from './ui'

/** "December" */
const monthName = (d: Date) => d.toLocaleDateString('en-IN', { month: 'long' })
/** First of the month for a "Dec 2026" label. */
const monthDate = (label: string) => new Date(Number(label.slice(4)), ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'].indexOf(label.slice(0, 3)), 1)
/** Blank counts as ₹0 here; anything else must be a valid amount. */
const amountOrZero = (s: string) => (s.trim() === '' ? 0 : parseAmount(s))

interface Props {
  now: Date
  /** Changes when the Expenses data reloads (e.g. "Try again"): load again with it. */
  refreshKey: unknown
  onAuthLost: () => void
}

interface Form {
  month: Date
  carried: string
  salary: string
}

/**
 * The month's starting balance. On the last day of the month, a "Salary credited" tick opens a
 * form for what the next month starts with: what's in the bank plus the salary, as typed. Nothing
 * is worked out from logged spending, which leaves out the small things.
 */
export function BalanceSection({ now, refreshKey, onAuthLost }: Props) {
  const [list, setList] = useState<MonthBalance[] | null>(null)
  const [form, setForm] = useState<Form | null>(null)
  const [error, setError] = useState<string | null>(null)
  const submit = useSubmit('balance', onAuthLost)

  useEffect(() => {
    let cancelled = false
    // A failed load stays quiet: the Expenses screen above already says so and offers a retry.
    loadBalances().then(
      (l) => !cancelled && setList(l),
      (e: unknown) => !cancelled && isGraphError(e, 'auth') && onAuthLost(),
    )
    return () => {
      cancelled = true
    }
  }, [refreshKey, onAuthLost])

  if (!list) return null

  const lastDay = isLastDayOfMonth(now)
  const target = balanceMonthFor(now) // next month on the last day, otherwise this one
  const targetBalance = balanceIn(list, target)
  const current = balanceIn(list, now)
  function open(month: Date, existing: MonthBalance | null) {
    setForm({
      month,
      carried: existing ? formatAmountInput(String(existing.carried)) : '',
      salary: existing ? formatAmountInput(String(existing.salary)) : '',
    })
    setError(null)
    submit.clearError()
  }

  const rows: MonthBalance[] = []
  if (current && current !== targetBalance) rows.push(current) // the last day: this month's is still running
  if (targetBalance) rows.push(targetBalance)

  return (
    <section aria-labelledby="balance-title" className="animate-rise [animation-delay:100ms]">
      <h2 id="balance-title" className="sr-only">
        Balance
      </h2>
      {error && <ErrorNote message={error} />}

      {rows.map((b) => (
        <BalanceRow
          key={b.month}
          balance={b}
          upcoming={monthLabel(now) !== b.month}
          editing={form !== null && monthLabel(form.month) === b.month}
          onEdit={() => open(monthDate(b.month), b)}
          onRemove={async () => {
            setError(null)
            try {
              setList(await removeBalance(monthDate(b.month)))
              if (form && monthLabel(form.month) === b.month) setForm(null)
              return true
            } catch (e) {
              if (isGraphError(e, 'auth')) onAuthLost()
              setError(`Couldn't remove that. ${describeError(e)}`)
              return false
            }
          }}
        />
      ))}

      {!targetBalance && !form && (
        <SalaryTick lastDay={lastDay} month={target} onTick={() => open(target, null)} />
      )}

      {form && (
        <BalanceForm
          form={form}
          submit={submit}
          onChange={(patch) => {
            setForm((f) => (f ? { ...f, ...patch } : f))
            submit.clearError()
          }}
          onCancel={() => {
            setForm(null)
            submit.clearError()
          }}
          onSave={async (salary, carried) => {
            const saved = await submit.run(async () => {
              setList(await setBalance({ month: form.month, salary, carried }))
            })
            if (saved) setForm(null)
          }}
        />
      )}
    </section>
  )
}

/** The big "Salary credited" tick: prominent on the last day of the month, quieter if it was missed. */
function SalaryTick({ lastDay, month, onTick }: { lastDay: boolean; month: Date; onTick: () => void }) {
  return (
    <label
      className={`flex min-h-16 cursor-pointer items-center gap-3.5 rounded-2xl border px-4 py-3.5 transition-colors active:scale-[0.99] ${
        lastDay ? 'border-accent/40 bg-accent-soft hover:border-accent' : 'border-line bg-card/60 hover:border-line-strong'
      }`}
    >
      <input type="checkbox" checked={false} onChange={onTick} className="peer sr-only" />
      <span
        className="grid size-7 shrink-0 place-items-center rounded-full border-2 border-line-strong bg-card text-transparent transition-colors peer-focus-visible:outline-2 peer-focus-visible:outline-offset-2 peer-focus-visible:outline-accent"
        aria-hidden
      >
        <Check size={14} weight="bold" />
      </span>
      <span className="min-w-0 flex-1">
        <span className="block text-[15px] font-medium text-ink">{lastDay ? 'Salary credited?' : `Start ${monthName(month)} with your balance`}</span>
        <span className="mt-0.5 block text-[13px] leading-snug text-muted">
          {lastDay
            ? `Tick it, then add what's in the bank plus salary to start ${monthName(month)}.`
            : `Add your bank balance plus salary for ${monthName(month)}.`}
        </span>
      </span>
      <Wallet size={20} className="shrink-0 text-muted" aria-hidden />
    </label>
  )
}

function BalanceForm({ form, submit, onChange, onCancel, onSave }: {
  form: Form
  submit: ReturnType<typeof useSubmit>
  onChange: (patch: Partial<Form>) => void
  onCancel: () => void
  onSave: (salary: number, carried: number) => Promise<void>
}) {
  const carried = amountOrZero(form.carried)
  const salary = amountOrZero(form.salary)
  const total = carried !== null && salary !== null ? roundMoney(carried + salary) : null
  const canSave = total !== null && total > 0
  const name = monthName(form.month)

  function onSubmit(e: FormEvent) {
    e.preventDefault()
    if (canSave) void onSave(salary!, carried!)
  }

  return (
    <form onSubmit={onSubmit} noValidate aria-label={`Starting balance for ${name}`} className="animate-rise mt-3 space-y-4 rounded-2xl border border-line bg-card p-4">
      <div className="flex items-center justify-between gap-3">
        <p className="flex items-center gap-2 text-[15px] font-medium text-ink">
          <span className="grid size-5 place-items-center rounded-full bg-accent text-paper" aria-hidden>
            <Check size={11} weight="bold" />
          </span>
          Salary credited · {name}
        </p>
        <button
          type="button"
          aria-label="Cancel"
          onClick={onCancel}
          className="grid size-8 shrink-0 place-items-center rounded-full text-muted transition-colors hover:text-ink"
        >
          <X size={15} weight="bold" aria-hidden />
        </button>
      </div>

      <div className="grid grid-cols-2 gap-2.5">
        <label className="block min-w-0">
          <span className="eyebrow mb-1.5 block">Bank balance</span>
          <input
            value={form.carried}
            onChange={(e) => onChange({ carried: formatAmountInput(e.target.value) })}
            inputMode="decimal"
            enterKeyHint="next"
            placeholder="₹0"
            autoComplete="off"
            aria-describedby="balance-hint"
            className={`${textInputClass} tabular`}
          />
        </label>
        <label className="block min-w-0">
          <span className="eyebrow mb-1.5 block">+ Salary</span>
          <input
            value={form.salary}
            onChange={(e) => onChange({ salary: formatAmountInput(e.target.value) })}
            inputMode="decimal"
            enterKeyHint="done"
            placeholder="₹0"
            autoComplete="off"
            className={`${textInputClass} tabular`}
          />
        </label>
      </div>

      <div className="flex items-baseline justify-between gap-3 border-t border-line pt-3">
        <span id="balance-hint" className="text-[13px] text-muted">
          {name} starts with
        </span>
        <span className="font-serif text-[26px] leading-none tracking-[-0.01em] tabular" aria-live="polite">
          {total === null ? '–' : formatINR(total)}
        </span>
      </div>

      <div>
        <SubmitButton state={submit.state} label="Save balance" savedLabel="Saved" disabled={!canSave} />
        {submit.error && <ErrorNote message={submit.error} />}
      </div>
    </form>
  )
}

/** One month's balance: what it starts with, and how that's made up. */
function BalanceRow({ balance: b, upcoming, editing, onEdit, onRemove }: {
  balance: MonthBalance
  /** Starts next month. */
  upcoming: boolean
  editing: boolean
  onEdit: () => void
  onRemove: () => Promise<boolean>
}) {
  const name = monthName(monthDate(b.month))
  return (
    <div className="border-b border-line py-3.5 last:border-b-0">
      <div className="flex items-center justify-between gap-3">
        <div className="min-w-0">
          <p className="eyebrow">{upcoming ? `${name} starts with` : `${name} started with`}</p>
          <p className="mt-1 font-serif text-[28px] leading-none tracking-[-0.01em] text-ink tabular">{formatINR(b.start)}</p>
        </div>
        <div className="flex shrink-0 items-center gap-1">
          <button
            type="button"
            aria-label={`Edit ${name} balance`}
            aria-pressed={editing}
            onClick={onEdit}
            className="grid size-9 place-items-center rounded-full text-faint transition-colors hover:bg-line/60 hover:text-ink active:scale-95 aria-pressed:text-accent"
          >
            <PencilSimple size={17} aria-hidden />
          </button>
          <DeleteButton label={`${name} balance`} onDelete={onRemove} />
        </div>
      </div>
      <p className="mt-1.5 text-[13px] text-muted">
        {formatINR(b.carried)} balance + {formatINR(b.salary)} salary
      </p>
    </div>
  )
}
