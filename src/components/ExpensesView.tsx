import { useCallback, useEffect, useRef, type FormEvent } from 'react'
import { CaretDown, Receipt } from '@phosphor-icons/react'
import { useDayData } from '../hooks/useDayData'
import { focusAfterSave, hasFinePointer } from '../lib/pointer'
import { useDelete } from '../hooks/useDelete'
import { useDraft } from '../hooks/useDraft'
import { useNow } from '../hooks/useNow'
import { useViewedDay } from '../hooks/useViewedDay'
import { useSubmit } from '../hooks/useSubmit'
import { newestFirst, resolveWhen } from '../lib/dates'
import { formatAmountInput, formatINR, parseAmount } from '../lib/money'
import { loadExpensesWithAutopay } from '../services/autopay'
import { describeError } from '../services/graphClient'
import {
  addExpense,
  CATEGORIES,
  deleteExpense,
  PAYMENT_METHODS,
  paymentLabel,
  UPI_APPS,
  type Category,
  type PaymentMethod,
  type UpiApp,
} from '../services/expenses'
import {
  AnimatedNumber,
  BigFigure,
  Card,
  DeleteButton,
  EmptyState,
  ErrorNote,
  FieldLabel,
  LoadError,
  MonthTotal,
  SkeletonRows,
  type FigureStatus,
  SectionTitle,
  SubmitButton,
  TodayHeading,
  textInputClass,
  WhenPill,
} from './ui'

interface Props {
  /** Changes when this panel is opened by click/tap (or first load): move focus to the first field. */
  focusToken: number
  day: string
  onAuthLost: () => void
}

interface Draft {
  amount: string
  category: Category
  item: string
  payment: PaymentMethod
  upiApp: UpiApp
  /** datetime-local value, or '' for "now". */
  when: string
  /** Idempotency id of the entry being saved. Kept with the draft (sessionStorage) so a retry,
   * even after a sign-in redirect, can never record the same expense twice. */
  id?: string
}
const EMPTY: Draft = { amount: '', category: 'Food', item: '', payment: 'UPI', upiApp: 'GPay', when: '' }

/** Shorter pill text; the full name is what's stored in Excel. */
const PAYMENT_PILL: Record<PaymentMethod, string> = {
  'Mastercard Credit Card': 'Mastercard',
  'RuPay Credit Card': 'RuPay',
  UPI: 'UPI',
  Cash: 'Cash',
}

export function ExpensesView({ focusToken, day, onAuthLost }: Props) {
  const [draft, setDraft] = useDraft<Draft>('expense', EMPTY)
  const now = useNow()
  const when = resolveWhen(draft.when, now)
  // Everything below the form shows the picked day, so it always matches where an entry goes.
  const view = useViewedDay(when.future ? null : when.picked, day, now)
  const load = useCallback(() => loadExpensesWithAutopay(new Date(), view.date), [view.date])
  const { data, setData, error: loadError, loading, retry } = useDayData(load, view.day, onAuthLost)
  const status: FigureStatus = data ? 'ready' : loading ? 'loading' : 'unavailable'
  const submit = useSubmit('expense', onAuthLost)
  const remove = useDelete('expense', (id: string) => deleteExpense(id, view.date), setData, onAuthLost)
  const amountRef = useRef<HTMLInputElement>(null)
  const itemRef = useRef<HTMLInputElement>(null)

  const amount = parseAmount(draft.amount)
  const amountInvalid = draft.amount !== '' && amount === null

  useEffect(() => {
    // Wait a frame: the panel was hidden until this render.
    if (focusToken && hasFinePointer()) requestAnimationFrame(() => amountRef.current?.focus({ preventScroll: true }))
  }, [focusToken])

  const update = (patch: Partial<Draft>) => {
    setDraft((d) => ({ ...d, ...patch, id: undefined })) // edited → a new entry, not a retry
    submit.clearError()
  }

  async function onSubmit(e: FormEvent) {
    e.preventDefault()
    if (amount === null) {
      amountRef.current?.focus()
      return
    }
    if (when.future) return
    const id = draft.id ?? crypto.randomUUID()
    setDraft((d) => ({ ...d, id }))
    const saved = await submit.run(async () => {
      setData(
        await addExpense({
          id,
          amount,
          category: draft.category,
          item: draft.item,
          payment: draft.payment,
          upiApp: draft.payment === 'UPI' ? draft.upiApp : undefined,
          at: when.picked ?? undefined,
        }),
      )
    })
    if (saved) {
      // Most expenses are paid the same way, so keep the payment choice for the next one. The
      // picked date stays too, for filling in several entries of a past day; ↺ goes back to now.
      setDraft({ ...EMPTY, payment: draft.payment, upiApp: draft.upiApp, when: draft.when })
      focusAfterSave(amountRef.current)
    }
  }

  const entries = data ? newestFirst(data.entries) : []

  return (
    <div className="space-y-6">
      <TodayHeading date={view.longLabel} word={view.word}>
        <MonthTotal status={status} testId="month-total" label={view.monthLabel}>
          <AnimatedNumber value={data?.monthTotal ?? 0} format={formatINR} />
        </MonthTotal>
        {loadError !== null && !loading && <LoadError message={describeError(loadError)} onRetry={retry} />}
        {data?.detailsInvalid && (
          <ErrorNote message={`${view.possessive} Excel data couldn't be read because the Details cell contains invalid JSON. Fix that cell in Excel. Daybook won't overwrite it.`} />
        )}
      </TodayHeading>

      <Card className="animate-rise [animation-delay:60ms]">
        <form onSubmit={onSubmit} noValidate aria-label="Add expense" className="space-y-4">
          <div>
            <FieldLabel
              htmlFor="amount"
              hint={<WhenPill value={draft.when} at={when.at} now={now} future={when.future} onChange={(v) => update({ when: v })} />}
            >
              Amount
            </FieldLabel>
            <div
              className={`flex items-baseline gap-2 border-b pb-2 transition-colors duration-200 focus-within:border-ink ${amountInvalid ? 'border-danger' : 'border-line-strong'}`}
            >
              <span className="font-serif text-[2.25rem] leading-none text-faint" aria-hidden>
                ₹
              </span>
              <input
                ref={amountRef}
                id="amount"
                name="amount"
                inputMode="decimal"
                autoComplete="off"
                enterKeyHint="next"
                placeholder="0"
                value={draft.amount}
                onChange={(e) => update({ amount: formatAmountInput(e.target.value) })}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault()
                    itemRef.current?.focus()
                  }
                }}
                aria-invalid={amountInvalid}
                aria-describedby={amountInvalid ? 'amount-error' : undefined}
                className="min-w-0 flex-1 bg-transparent font-serif text-[2.5rem] leading-none tracking-[-0.02em] tabular focus:outline-none"
              />
            </div>
            {amountInvalid && (
              <p id="amount-error" className="mt-1.5 text-xs text-danger">
                Enter an amount above ₹0
              </p>
            )}
          </div>

          <fieldset>
            <legend className="eyebrow mb-2">Category</legend>
            <div className="flex flex-wrap gap-1.5">
              {CATEGORIES.map((c) => (
                <label key={c} className="relative cursor-pointer">
                  <input
                    type="radio"
                    name="category"
                    value={c}
                    checked={draft.category === c}
                    onChange={() => update({ category: c })}
                    className="peer sr-only"
                  />
                  <span className={pillClass}>
                    {c}
                  </span>
                </label>
              ))}
            </div>
          </fieldset>

          <div role="radiogroup" aria-labelledby="paid-with">
            <div className="mb-2 flex h-8 items-center justify-between gap-3">
              <span id="paid-with" className="eyebrow">
                Paid with
              </span>
              {draft.payment === 'UPI' && (
                <div className="animate-rise relative">
                  <select
                    aria-label="UPI app"
                    name="upiApp"
                    value={draft.upiApp}
                    onChange={(e) => update({ upiApp: e.target.value as UpiApp })}
                    className="h-8 cursor-pointer appearance-none rounded-full border border-line bg-paper/60 pr-8 pl-3.5 text-base text-ink transition-colors hover:border-line-strong focus:border-ink focus:outline-none"
                  >
                    {UPI_APPS.map((a) => (
                      <option key={a} value={a}>
                        {a}
                      </option>
                    ))}
                  </select>
                  <CaretDown
                    size={12}
                    weight="bold"
                    className="pointer-events-none absolute top-1/2 right-2.5 -translate-y-1/2 text-muted"
                    aria-hidden
                  />
                </div>
              )}
            </div>
            <div className="flex flex-wrap gap-1.5">
              {PAYMENT_METHODS.map((m) => (
                <label key={m} className="relative cursor-pointer">
                  <input
                    type="radio"
                    name="payment"
                    value={m}
                    aria-label={m}
                    checked={draft.payment === m}
                    onChange={() => update({ payment: m })}
                    className="peer sr-only"
                  />
                  <span className={pillClass} aria-hidden>
                    {PAYMENT_PILL[m]}
                  </span>
                </label>
              ))}
            </div>
          </div>

          <div>
            <FieldLabel htmlFor="item">Where / What</FieldLabel>
            <input
              ref={itemRef}
              id="item"
              name="item"
              autoComplete="off"
              autoCapitalize="sentences"
              enterKeyHint="done"
              maxLength={120}
              placeholder="What did you spend on?"
              value={draft.item}
              onChange={(e) => update({ item: e.target.value })}
              className={textInputClass}
            />
          </div>

          <div>
            <SubmitButton state={submit.state} label="Add expense" disabled={amount === null || when.future} />
            {submit.error && <ErrorNote message={submit.error} />}
          </div>
        </form>
      </Card>

      <section aria-label="Totals" className="animate-rise pt-2 [animation-delay:90ms]">
        <BigFigure label={`spent ${view.when}`} status={status}>
          <AnimatedNumber value={data?.todayTotal ?? 0} format={formatINR} />
        </BigFigure>
      </section>

      <section aria-labelledby="expense-activity" className="animate-rise [animation-delay:120ms]">
        <SectionTitle aside={entries.length > 0 ? `${entries.length} ${entries.length === 1 ? 'entry' : 'entries'}` : undefined}>
          <span id="expense-activity">{view.possessive} activity</span>
        </SectionTitle>
        {remove.error && <ErrorNote message={remove.error} />}
        {entries.length === 0 ? (
          status !== 'ready' ? (
            loading && <SkeletonRows />
          ) : (
            <EmptyState
              icon={<Receipt size={20} aria-hidden />}
              title={view.isToday ? 'No expenses yet today.' : `No expenses ${view.when}.`}
              body={view.isToday ? 'When you spend something, note it above. It takes a few seconds.' : 'Anything you add above now goes to this day.'}
            />
          )
        ) : (
          <ul>
            {entries.map((e, i) => (
              <li
                key={e.id ?? `${e.time}-${i}`}
                className="animate-rise flex items-center justify-between gap-4 border-b border-line py-3.5 last:border-b-0"
              >
                <div className="min-w-0">
                  <p className="truncate text-[15px] text-ink">{e.item || e.category}</p>
                  <p className="mt-0.5 flex min-w-0 items-center gap-2 text-[13px] text-muted">
                    <span className="shrink-0">{e.category}</span>
                    <span className="size-0.5 shrink-0 rounded-full bg-faint" aria-hidden />
                    {paymentLabel(e) && (
                      <>
                        <span className="truncate">{paymentLabel(e)}</span>
                        <span className="size-0.5 shrink-0 rounded-full bg-faint" aria-hidden />
                      </>
                    )}
                    <span className="shrink-0 font-mono text-xs tabular">{e.auto ? 'Autopay' : e.time}</span>
                  </p>
                </div>
                <div className="flex shrink-0 items-center gap-2">
                  <p className="font-serif text-[22px] tracking-[-0.01em] tabular">{formatINR(Number(e.amount) || 0)}</p>
                  {e.id && <DeleteButton label={`${e.item || e.category} ${formatINR(Number(e.amount) || 0)}`} onDelete={() => remove.run(e.id!)} />}
                </div>
              </li>
            ))}
          </ul>
        )}
      </section>
    </div>
  )
}

const pillClass =
  'flex h-8 items-center rounded-full border border-line px-3 text-[13px] text-ink-soft transition-[background-color,border-color,color,transform] duration-200 ease-out-soft select-none peer-checked:border-ink peer-checked:bg-ink peer-checked:text-paper peer-focus-visible:outline-2 peer-focus-visible:outline-offset-2 peer-focus-visible:outline-accent hover:border-line-strong active:scale-95'
