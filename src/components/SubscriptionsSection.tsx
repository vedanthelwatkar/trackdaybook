import { useEffect, useState, type FormEvent } from 'react'
import { ArrowsClockwise, CaretDown, Plus, X } from '@phosphor-icons/react'
import { useSubmit } from '../hooks/useSubmit'
import { formatAmountInput, formatINR, parseAmount } from '../lib/money'
import { PAYMENT_METHODS, UPI_APPS, type PaymentMethod, type UpiApp } from '../services/expenses'
import { describeError, isGraphError } from '../services/graphClient'
import { addSubscription, loadSubscriptions, nextCharge, removeSubscription, type Subscription } from '../services/subscriptions'
import { DeleteButton, ErrorNote, SectionTitle, SubmitButton, textInputClass } from './ui'

/** 1st, 2nd, 3rd, 4th … 21st, 22nd, 23rd … 31st */
function ordinal(n: number): string {
  const s = n % 100 >= 11 && n % 100 <= 13 ? 'th' : ({ 1: 'st', 2: 'nd', 3: 'rd' } as Record<number, string>)[n % 10] ?? 'th'
  return `${n}${s}`
}

const shortDate = (d: Date) => d.toLocaleDateString('en-IN', { day: 'numeric', month: 'short' })

interface Form {
  name: string
  amount: string
  day: number
  payment: PaymentMethod
  upiApp: UpiApp
}
const emptyForm = (): Form => ({ name: '', amount: '', day: new Date().getDate(), payment: 'UPI', upiApp: 'GPay' })

/**
 * Monthly subscriptions (Netflix on the 5th …), kept in the workbook's Subscriptions sheet and
 * added to the day's expenses automatically. `onChanged` reloads the day so a charge due today shows.
 */
export function SubscriptionsSection({ onChanged, onAuthLost }: { onChanged: () => void; onAuthLost: () => void }) {
  const [list, setList] = useState<Subscription[] | null>(null)
  const [loadError, setLoadError] = useState<string | null>(null)
  const [adding, setAdding] = useState(false)
  const [form, setForm] = useState<Form>(emptyForm)
  /** Idempotency id for the subscription being added, kept until it's saved. */
  const [pendingId, setPendingId] = useState<string | null>(null)
  const [removeError, setRemoveError] = useState<string | null>(null)
  const submit = useSubmit('subscription', onAuthLost)

  useEffect(() => {
    let cancelled = false
    loadSubscriptions().then(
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

  const amount = parseAmount(form.amount)
  const name = form.name.trim()
  const canAdd = name !== '' && amount !== null
  const edit = (patch: Partial<Form>) => {
    setForm((f) => ({ ...f, ...patch }))
    setPendingId(null) // changed: a new subscription, not a retry
    submit.clearError()
  }

  async function onAdd(e: FormEvent) {
    e.preventDefault()
    if (!canAdd) return
    const id = pendingId ?? crypto.randomUUID().slice(0, 8)
    setPendingId(id)
    const saved = await submit.run(async () => {
      setList(
        await addSubscription({
          id,
          name,
          amount: amount!,
          day: form.day,
          payment: form.payment,
          upiApp: form.payment === 'UPI' ? form.upiApp : undefined,
        }),
      )
    })
    if (saved) {
      setForm(emptyForm())
      setPendingId(null)
      setAdding(false)
      onChanged()
    }
  }

  const monthly = (list ?? []).reduce((a, s) => a + s.amount, 0)
  // Today's charge is added as soon as it's due, so the one to show is the next after today.
  const today = new Date()
  const tomorrow = new Date(today.getFullYear(), today.getMonth(), today.getDate() + 1)
  const firstCharge = nextCharge({ day: form.day, start: new Date() })

  return (
    <section aria-labelledby="subscriptions-title" className="animate-rise [animation-delay:150ms]">
      <SectionTitle aside={list && list.length > 0 ? `${formatINR(monthly)} a month` : undefined}>
        <span id="subscriptions-title">Subscriptions</span>
      </SectionTitle>
      {loadError && <ErrorNote message={loadError} />}
      {removeError && <ErrorNote message={removeError} />}

      {list && list.length > 0 && (
        <ul>
          {list.map((s) => (
            <li key={s.id} className="flex items-center justify-between gap-3 border-b border-line py-3.5 last:border-b-0">
              <div className="min-w-0">
                <p className="truncate text-[15px] text-ink">{s.name}</p>
                <p className="mt-0.5 truncate text-[13px] text-muted">
                  {ordinal(s.day)} of each month · {s.payment === 'UPI' && s.upiApp ? `UPI · ${s.upiApp}` : s.payment}
                </p>
                <p className="mt-0.5 text-[13px] text-muted">Next on {shortDate(nextCharge(s, tomorrow))}</p>
              </div>
              <div className="flex shrink-0 items-center gap-2">
                <p className="font-serif text-[22px] tracking-[-0.01em] tabular">{formatINR(s.amount)}</p>
                <DeleteButton
                  label={`${s.name} subscription`}
                  onDelete={async () => {
                    setRemoveError(null)
                    try {
                      setList(await removeSubscription(s.id))
                      return true
                    } catch (e) {
                      if (isGraphError(e, 'auth')) onAuthLost()
                      setRemoveError(`Couldn't remove that subscription. ${describeError(e)}`)
                      return false
                    }
                  }}
                />
              </div>
            </li>
          ))}
        </ul>
      )}
      {list && list.length === 0 && !adding && (
        <p className="py-3 text-sm text-muted">
          Add the ones that charge you every month. Daybook adds each to Subscriptions on its day, even if you don't open the app.
        </p>
      )}

      {!adding ? (
        <button
          type="button"
          onClick={() => setAdding(true)}
          disabled={list === null && loadError === null}
          className="mt-3 flex h-10 items-center gap-2 rounded-full border border-line bg-card/60 px-4 text-sm text-ink-soft transition-colors hover:border-line-strong hover:text-ink disabled:opacity-50"
        >
          <Plus size={15} weight="bold" aria-hidden />
          Add subscription
        </button>
      ) : (
        <form onSubmit={onAdd} noValidate aria-label="Add subscription" className="animate-rise mt-3 space-y-4 rounded-2xl border border-line bg-card p-4">
          <div className="flex items-center justify-between">
            <p className="flex items-center gap-2 text-[15px] font-medium text-ink">
              <ArrowsClockwise size={16} aria-hidden />
              New subscription
            </p>
            <button
              type="button"
              aria-label="Cancel adding a subscription"
              onClick={() => {
                setAdding(false)
                submit.clearError()
              }}
              className="grid size-8 place-items-center rounded-full text-muted transition-colors hover:text-ink"
            >
              <X size={15} weight="bold" aria-hidden />
            </button>
          </div>

          <div className="grid grid-cols-[minmax(0,1fr)_7.5rem] gap-2.5">
            <label className="block">
              <span className="eyebrow mb-1.5 block">Name</span>
              <input
                value={form.name}
                onChange={(e) => edit({ name: e.target.value })}
                placeholder="Netflix"
                maxLength={60}
                autoCapitalize="words"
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
                placeholder="₹199"
                autoComplete="off"
                className={`${textInputClass} tabular`}
              />
            </label>
          </div>

          <div className="flex flex-wrap items-end gap-2.5">
            <label className="block">
              <span className="eyebrow mb-1.5 block">Every month on</span>
              <span className="relative block">
                <select
                  value={form.day}
                  onChange={(e) => edit({ day: Number(e.target.value) })}
                  className="h-11 cursor-pointer appearance-none rounded-[10px] border border-line bg-paper/60 pr-9 pl-3.5 text-base text-ink transition-colors hover:border-line-strong focus:border-ink focus:outline-none"
                >
                  {Array.from({ length: 31 }, (_, i) => i + 1).map((d) => (
                    <option key={d} value={d}>
                      the {ordinal(d)}
                    </option>
                  ))}
                </select>
                <CaretDown size={12} weight="bold" className="pointer-events-none absolute top-1/2 right-3 -translate-y-1/2 text-muted" aria-hidden />
              </span>
            </label>
            {form.payment === 'UPI' && (
              <label className="block">
                <span className="eyebrow mb-1.5 block">UPI app</span>
                <span className="relative block">
                  <select
                    value={form.upiApp}
                    onChange={(e) => edit({ upiApp: e.target.value as UpiApp })}
                    className="h-11 cursor-pointer appearance-none rounded-[10px] border border-line bg-paper/60 pr-9 pl-3.5 text-base text-ink transition-colors hover:border-line-strong focus:border-ink focus:outline-none"
                  >
                    {UPI_APPS.map((a) => (
                      <option key={a} value={a}>
                        {a}
                      </option>
                    ))}
                  </select>
                  <CaretDown size={12} weight="bold" className="pointer-events-none absolute top-1/2 right-3 -translate-y-1/2 text-muted" aria-hidden />
                </span>
              </label>
            )}
          </div>

          <div role="radiogroup" aria-label="Paid with" className="flex flex-wrap gap-1.5">
            {PAYMENT_METHODS.map((m) => (
              <button
                key={m}
                type="button"
                role="radio"
                aria-checked={form.payment === m}
                onClick={() => edit({ payment: m })}
                className="h-8 rounded-full border border-line px-3 text-[13px] text-ink-soft transition-colors duration-200 hover:border-line-strong aria-checked:border-ink aria-checked:bg-ink aria-checked:text-paper"
              >
                {m}
              </button>
            ))}
          </div>

          <p className="text-xs text-muted">
            First charge {shortDate(firstCharge)}, then the {ordinal(form.day)} of every month
            {form.day > 28 ? ' (or the last day of shorter months)' : ''}. Already paid this month? Add it as a normal expense.
          </p>

          <div>
            <SubmitButton state={submit.state} label="Add subscription" savedLabel="Added" disabled={!canAdd} />
            {submit.error && <ErrorNote message={submit.error} />}
          </div>
        </form>
      )}
    </section>
  )
}
