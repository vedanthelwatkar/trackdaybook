import { useEffect, useState, type FormEvent } from 'react'
import { Coins, X } from '@phosphor-icons/react'
import { useSubmit } from '../hooks/useSubmit'
import { dayKey, fromDayKey } from '../lib/dates'
import { formatAmountInput, formatINR, parseAmount } from '../lib/money'
import { describeError, isGraphError } from '../services/graphClient'
import { addIncome, INCOME_METHODS, incomeIn, loadIncome, removeIncome, type Income, type IncomeMethod } from '../services/income'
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
}
const emptyForm = (): Form => ({ amount: '', source: '', date: isoDay(new Date()), via: 'UPI' })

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
  const canAdd = amount !== null && at !== null && !Number.isNaN(at.getTime()) && !future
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
      setList(await addIncome({ id, amount: amount!, source: form.source || 'Freelance', via: form.via, at: at! }))
    })
    if (saved) {
      setForm(emptyForm())
      setPendingId(null)
      setAdding(false)
    }
  }

  const thisMonth = list ? incomeIn(list, today.getFullYear(), today.getMonth()) : []
  const monthTotal = thisMonth.reduce((a, i) => a + i.amount, 0)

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
            <li key={i.id} className="flex items-center justify-between gap-3 border-b border-line py-3.5 last:border-b-0">
              <div className="min-w-0">
                <p className="truncate text-[15px] text-ink">{i.source || 'Income'}</p>
                <p className="mt-0.5 truncate text-[13px] text-muted">
                  {shortDate(i.day)}
                  {i.via ? ` · ${i.via}` : ''}
                </p>
              </div>
              <div className="flex shrink-0 items-center gap-2">
                <p className="font-serif text-[22px] tracking-[-0.01em] text-ink tabular">+{formatINR(i.amount)}</p>
                <DeleteButton
                  label={`income ${i.source} ${formatINR(i.amount)}`}
                  onDelete={async () => {
                    setRemoveError(null)
                    try {
                      setList(await removeIncome(i.id))
                      return true
                    } catch (e) {
                      if (isGraphError(e, 'auth')) onAuthLost()
                      setRemoveError(`Couldn't remove that payment. ${describeError(e)}`)
                      return false
                    }
                  }}
                />
              </div>
            </li>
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
