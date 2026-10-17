import { useEffect, useState, type FormEvent } from 'react'
import { ArrowBendDownRight, Coins, Minus, X } from '@phosphor-icons/react'
import { useSubmit } from '../hooks/useSubmit'
import { dayKey, fromDayKey } from '../lib/dates'
import { formatAmountInput, formatINR, parseAmount } from '../lib/money'
import { describeError, isGraphError } from '../services/graphClient'
import {
  addDeduction,
  addIncome,
  INCOME_METHODS,
  incomeIn,
  loadIncome,
  removeDeduction,
  removeIncome,
  type Income,
  type IncomeMethod,
} from '../services/income'
import { DeleteButton, ErrorNote, SectionTitle, SubmitButton, textInputClass } from './ui'

const shortDate = (day: string) => fromDayKey(day).toLocaleDateString('en-IN', { day: 'numeric', month: 'short' })
/** yyyy-mm-dd for a date input. */
const isoDay = (d: Date) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`

interface Form {
  amount: string
  source: string
  /** yyyy-mm-dd */
  date: string
  via: IncomeMethod
  /** Part of it passed straight on: to whom, and how much. */
  deductOn: boolean
  deductTo: string
  deductAmount: string
}
const emptyForm = (): Form => ({ amount: '', source: '', date: isoDay(new Date()), via: 'UPI', deductOn: false, deductTo: '', deductAmount: '' })

/**
 * Extra income (freelance payments …), kept in the workbook's Income sheet. Shows this month's,
 * with an inline form to add one. It's separate from spending: nothing here changes the totals above.
 */
export function IncomeSection({ onAuthLost }: { onAuthLost: () => void }) {
  const [list, setList] = useState<Income[] | null>(null)
  const [loadError, setLoadError] = useState<string | null>(null)
  const [adding, setAdding] = useState(false)
  const [form, setForm] = useState<Form>(emptyForm)
  /** Idempotency id for the payment being added, kept until it's saved. */
  const [pendingId, setPendingId] = useState<string | null>(null)
  const [removeError, setRemoveError] = useState<string | null>(null)
  const submit = useSubmit('income', onAuthLost)

  useEffect(() => {
    let cancelled = false
    loadIncome().then(
      (l) => !cancelled && setList(l),
      (e: unknown) => {
        if (cancelled) return
        setLoadError(describeError(e))
        if (isGraphError(e, 'auth')) onAuthLost()
      },
    )
    return () => {
      cancelled = true
    }
  }, [onAuthLost])

  const today = new Date()
  const amount = parseAmount(form.amount)
  const at = form.date ? new Date(`${form.date}T12:00`) : null
  const future = at !== null && dayKey(at) !== dayKey(today) && at > today
  const deductAmount = form.deductOn ? parseAmount(form.deductAmount) : null
  const deductTooMuch = deductAmount !== null && amount !== null && deductAmount > amount
  const deductIncomplete = form.deductOn && (deductAmount === null || !form.deductTo.trim())
  const canAdd = amount !== null && at !== null && !Number.isNaN(at.getTime()) && !future && !deductTooMuch && !deductIncomplete
  const edit = (patch: Partial<Form>) => {
    setForm((f) => ({ ...f, ...patch }))
    setPendingId(null) // changed: a new payment, not a retry
    submit.clearError()
  }

  async function onAdd(e: FormEvent) {
    e.preventDefault()
    if (!canAdd) return
    const id = pendingId ?? crypto.randomUUID().slice(0, 8)
    setPendingId(id)
    const saved = await submit.run(async () => {
      setList(
        await addIncome({
          id,
          amount: amount!,
          source: form.source || 'Freelance',
          via: form.via,
          at: at!,
          ...(form.deductOn && deductAmount !== null ? { deduction: { id: `${id}-d`, to: form.deductTo, amount: deductAmount } } : {}),
        }),
      )
    })
    if (saved) {
      setForm(emptyForm())
      setPendingId(null)
      setAdding(false)
    }
  }

  const thisMonth = list ? incomeIn(list, today.getFullYear(), today.getMonth()) : []
  const monthTotal = thisMonth.reduce((a, i) => a + i.kept, 0)
  const failed = (what: string) => (e: unknown) => {
    if (isGraphError(e, 'auth')) onAuthLost()
    setRemoveError(`Couldn't ${what}. ${describeError(e)}`)
  }

  return (
    <section aria-labelledby="income-title" className="animate-rise [animation-delay:140ms]">
      <SectionTitle aside={thisMonth.length > 0 ? `${formatINR(monthTotal)} this month` : undefined}>
        <span id="income-title">Extra income</span>
      </SectionTitle>
      {loadError && <ErrorNote message={loadError} />}
      {removeError && <ErrorNote message={removeError} />}

      {thisMonth.length > 0 && (
        <ul>
          {thisMonth.map((i) => (
            <IncomeRow
              key={i.id}
              income={i}
              onRemove={async () => {
                setRemoveError(null)
                try {
                  setList(await removeIncome(i.id))
                  return true
                } catch (e) {
                  failed('remove that payment')(e)
                  return false
                }
              }}
              onRemoveDeduction={async (deductionId) => {
                setRemoveError(null)
                try {
                  setList(await removeDeduction(i.id, deductionId))
                  return true
                } catch (e) {
                  failed('remove that')(e)
                  return false
                }
              }}
              onDeduct={async (d) => {
                setRemoveError(null)
                try {
                  setList(await addDeduction(i.id, d))
                  return true
                } catch (e) {
                  failed('save that')(e)
                  return false
                }
              }}
            />
          ))}
        </ul>
      )}
      {list && thisMonth.length === 0 && !adding && (
        <p className="py-3 text-sm text-muted">Freelance payments and other money coming in. It’s kept apart from your spending.</p>
      )}

      {!adding ? (
        <button
          type="button"
          onClick={() => setAdding(true)}
          disabled={list === null && loadError === null}
          className="mt-3 flex h-10 items-center gap-2 rounded-full border border-line bg-card/60 px-4 text-sm text-ink-soft transition-colors hover:border-line-strong hover:text-ink disabled:opacity-50"
        >
          <Coins size={16} aria-hidden />
          Add income
        </button>
      ) : (
        <form onSubmit={onAdd} noValidate aria-label="Add income" className="animate-rise mt-3 space-y-4 rounded-2xl border border-line bg-card p-4">
          <div className="flex items-center justify-between">
            <p className="flex items-center gap-2 text-[15px] font-medium text-ink">
              <Coins size={16} aria-hidden />
              Money in
            </p>
            <button
              type="button"
              aria-label="Cancel adding income"
              onClick={() => {
                setAdding(false)
                submit.clearError()
              }}
              className="grid size-8 place-items-center rounded-full text-muted transition-colors hover:text-ink"
            >
              <X size={15} weight="bold" aria-hidden />
            </button>
          </div>

          <div className="grid grid-cols-[minmax(0,1fr)_8rem] gap-2.5">
            <label className="block">
              <span className="eyebrow mb-1.5 block">From / for</span>
              <input
                value={form.source}
                onChange={(e) => edit({ source: e.target.value })}
                placeholder="Freelance"
                maxLength={80}
                autoCapitalize="sentences"
                autoComplete="off"
                className={textInputClass}
              />
            </label>
            <label className="block">
              <span className="eyebrow mb-1.5 block">Amount</span>
              <input
                value={form.amount}
                onChange={(e) => edit({ amount: formatAmountInput(e.target.value) })}
                inputMode="decimal"
                placeholder="₹5,000"
                autoComplete="off"
                className={`${textInputClass} tabular`}
              />
            </label>
          </div>

          <label className="block w-fit">
            <span className="eyebrow mb-1.5 block">Received on</span>
            <input
              type="date"
              value={form.date}
              max={isoDay(today)}
              onChange={(e) => edit({ date: e.target.value })}
              className="h-11 rounded-[10px] border border-line bg-paper/60 px-3.5 text-base text-ink transition-colors hover:border-line-strong focus:border-ink focus:outline-none"
            />
          </label>

          <div role="radiogroup" aria-label="Received via" className="flex flex-wrap gap-1.5">
            {INCOME_METHODS.map((m) => (
              <button
                key={m}
                type="button"
                role="radio"
                aria-checked={form.via === m}
                onClick={() => edit({ via: m })}
                className="h-8 rounded-full border border-line px-3 text-[13px] text-ink-soft transition-colors duration-200 hover:border-line-strong aria-checked:border-ink aria-checked:bg-ink aria-checked:text-paper"
              >
                {m}
              </button>
            ))}
          </div>

          {!form.deductOn ? (
            <button
              type="button"
              onClick={() => edit({ deductOn: true })}
              className="flex h-8 items-center gap-1.5 rounded-full border border-line px-3 text-[13px] text-ink-soft transition-colors hover:border-line-strong hover:text-ink active:scale-95"
            >
              <Minus size={14} aria-hidden />
              Deduct from it
            </button>
          ) : (
            <fieldset className="animate-rise min-w-0 rounded-xl border border-line p-3">
              <div className="mb-2 flex items-center justify-between gap-3">
                <legend className="eyebrow">Passed on</legend>
                <button
                  type="button"
                  onClick={() => edit({ deductOn: false, deductTo: '', deductAmount: '' })}
                  className="flex h-7 items-center gap-1 rounded-full px-2 text-[13px] text-muted transition-colors hover:text-ink"
                >
                  <X size={12} weight="bold" aria-hidden />
                  No deduction
                </button>
              </div>
              <div className="grid grid-cols-[minmax(0,1fr)_7rem] gap-2">
                <input
                  aria-label="Sent to"
                  value={form.deductTo}
                  onChange={(e) => edit({ deductTo: e.target.value })}
                  placeholder="Sent to"
                  maxLength={60}
                  autoCapitalize="words"
                  autoComplete="off"
                  className={deductInputClass}
                />
                <input
                  aria-label="Amount sent"
                  value={form.deductAmount}
                  onChange={(e) => edit({ deductAmount: formatAmountInput(e.target.value) })}
                  inputMode="decimal"
                  placeholder="₹0"
                  autoComplete="off"
                  className={`${deductInputClass} tabular`}
                />
              </div>
              <p className={`mt-2 text-xs ${deductTooMuch ? 'text-danger' : 'text-muted'}`} aria-live="polite">
                {deductTooMuch
                  ? 'That’s more than you received.'
                  : amount !== null && deductAmount !== null
                    ? `You keep ${formatINR(amount - deductAmount)}. Only that counts as income.`
                    : 'Money you sent on to someone else out of this. It isn’t counted as income or spending.'}
              </p>
            </fieldset>
          )}

          <div>
            <SubmitButton state={submit.state} label="Add income" savedLabel="Added" disabled={!canAdd} />
            {future && <p className="mt-1.5 text-xs text-danger">That date is still to come.</p>}
            {submit.error && <ErrorNote message={submit.error} />}
          </div>
        </form>
      )}
    </section>
  )
}

const deductInputClass =
  'h-10 min-w-0 rounded-[10px] border border-line bg-paper/60 px-3 text-base text-ink transition-colors hover:border-line-strong focus:border-ink focus:outline-none'

/** One payment: what was kept, what was passed on (each removable), and a way to deduct more. */
function IncomeRow({ income: i, onRemove, onRemoveDeduction, onDeduct }: {
  income: Income
  onRemove: () => Promise<boolean>
  onRemoveDeduction: (id: string) => Promise<boolean>
  onDeduct: (d: { id: string; to: string; amount: number }) => Promise<boolean>
}) {
  const [open, setOpen] = useState(false)
  const [to, setTo] = useState('')
  const [amountText, setAmountText] = useState('')
  const [saving, setSaving] = useState(false)
  /** Idempotency id for the deduction being saved, kept until it's saved. */
  const [pendingId, setPendingId] = useState<string | null>(null)
  const amount = parseAmount(amountText)
  const tooMuch = amount !== null && amount > i.kept
  const label = i.source || 'Income'

  async function save(e: FormEvent) {
    e.preventDefault()
    if (amount === null || tooMuch || !to.trim()) return
    const id = pendingId ?? crypto.randomUUID().slice(0, 8)
    setPendingId(id)
    setSaving(true)
    const ok = await onDeduct({ id, to, amount })
    setSaving(false)
    if (ok) {
      setOpen(false)
      setTo('')
      setAmountText('')
      setPendingId(null)
    }
  }

  return (
    <li className="border-b border-line py-3.5 last:border-b-0">
      <div className="flex items-center justify-between gap-3">
        <div className="min-w-0">
          <p className="truncate text-[15px] text-ink">{label}</p>
          <p className="mt-0.5 truncate text-[13px] text-muted">
            {shortDate(i.day)}
            {i.via ? ` · ${i.via}` : ''}
          </p>
        </div>
        <div className="flex shrink-0 items-center gap-2">
          <p className="font-serif text-[22px] tracking-[-0.01em] text-ink tabular">+{formatINR(i.kept)}</p>
          <DeleteButton label={`income ${label} ${formatINR(i.amount)}`} onDelete={onRemove} />
        </div>
      </div>

      {i.deducted > 0 && <p className="mt-1.5 text-[13px] text-muted">{formatINR(i.amount)} received, passed on:</p>}
      {i.deductions.length > 0 && (
        <ul className="space-y-0.5" aria-label={`Passed on from ${label}`}>
          {i.deductions.map((d) => (
            <li key={d.id} className="flex items-center justify-between gap-2 text-[13px] text-muted">
              <span className="flex min-w-0 items-center gap-1.5">
                <ArrowBendDownRight size={13} className="shrink-0" aria-hidden />
                <span className="truncate">
                  {formatINR(d.amount)} to {d.to || 'someone'}
                  {d.day && d.day !== i.day ? ` · ${shortDate(d.day)}` : ''}
                </span>
              </span>
              <DeleteButton label={`${formatINR(d.amount)} to ${d.to || 'someone'} from ${label}`} onDelete={() => onRemoveDeduction(d.id)} />
            </li>
          ))}
        </ul>
      )}

      {!open ? (
        i.kept > 0 &&
        !i.deductionsInvalid && (
          <button
            type="button"
            onClick={() => setOpen(true)}
            aria-label={`Deduct from ${label}`}
            className="mt-1.5 flex h-7 items-center gap-1 rounded-full px-1 text-[13px] text-muted transition-colors hover:text-ink"
          >
            <Minus size={12} weight="bold" aria-hidden />
            Deduct
          </button>
        )
      ) : (
        <form onSubmit={save} noValidate aria-label={`Deduct from ${label}`} className="animate-rise mt-2 space-y-2">
          <div className="grid grid-cols-[minmax(0,1fr)_7rem] gap-2">
            <input
              aria-label="Sent to"
              value={to}
              onChange={(e) => {
                setTo(e.target.value)
                setPendingId(null)
              }}
              placeholder="Sent to"
              maxLength={60}
              autoCapitalize="words"
              autoComplete="off"
              className={deductInputClass}
            />
            <input
              aria-label="Amount sent"
              value={amountText}
              onChange={(e) => {
                setAmountText(formatAmountInput(e.target.value))
                setPendingId(null)
              }}
              inputMode="decimal"
              placeholder="₹0"
              autoComplete="off"
              className={`${deductInputClass} tabular`}
            />
          </div>
          <div className="flex items-center justify-between gap-2">
            <p className={`text-xs ${tooMuch ? 'text-danger' : 'text-muted'}`} aria-live="polite">
              {tooMuch ? `Only ${formatINR(i.kept)} is left of this.` : amount !== null ? `You keep ${formatINR(i.kept - amount)}.` : `${formatINR(i.kept)} left of this.`}
            </p>
            <div className="flex shrink-0 gap-1.5">
              <button
                type="button"
                onClick={() => setOpen(false)}
                className="h-9 rounded-full px-3 text-sm text-muted transition-colors hover:text-ink"
              >
                Cancel
              </button>
              <button
                type="submit"
                disabled={saving || amount === null || tooMuch || !to.trim()}
                className="h-9 rounded-full bg-ink px-4 text-sm text-paper transition-opacity disabled:opacity-40"
              >
                {saving ? 'Saving…' : 'Deduct'}
              </button>
            </div>
          </div>
        </form>
      )}
    </li>
  )
}
