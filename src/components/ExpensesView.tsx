import { useCallback, useEffect, useRef, useState, type FormEvent } from 'react'
import { CaretDown, PencilSimple, Receipt, X } from '@phosphor-icons/react'
import { useDayData } from '../hooks/useDayData'
import { focusAfterSave, hasFinePointer } from '../lib/pointer'
import { useDelete } from '../hooks/useDelete'
import { useDraft } from '../hooks/useDraft'
import { BalanceSection } from './BalanceSection'
import { IncomeSection } from './IncomeSection'
import { OwedSection } from './OwedSection'
import { SplitField } from './SplitField'
import { planSplit, type Person, type SplitDraft } from '../lib/split'
import { SubscriptionsSection } from './SubscriptionsSection'
import { useNow } from '../hooks/useNow'
import { useViewedDay } from '../hooks/useViewedDay'
import { useSubmit } from '../hooks/useSubmit'
import { fromDayKey, fromLocalInput, newestFirst, resolveWhen, toLocalInput } from '../lib/dates'
import { formatAmountInput, formatINR, parseAmount } from '../lib/money'
import { loadExpensesWithAutopay } from '../services/autopay'
import { describeError } from '../services/graphClient'
import {
  addExpense,
  CATEGORIES,
  equalShare,
  deleteExpense,
  updateExpense,
  type ExpenseEntry,
  PAYMENT_METHODS,
  paymentLabel,
  stillOwed,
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
  /** Set while an existing entry is being edited: which one, and the date pill to go back to. */
  editing?: { id: string; day: string; auto: boolean; item: string; previousWhen: string }
  /** Paid for others too (drafts saved before splits existed lack these). */
  splitOn?: boolean
  split?: Person[]
  /** A name typed but not added yet. */
  splitName?: string
  /** Split equally (the default; undefined in older drafts), or by the shares typed in. */
  splitEqual?: boolean
  /** Your own share as typed when not split equally; blank means whatever is left. */
  splitMine?: string
}
const EMPTY: Draft = {
  amount: '',
  category: 'Food',
  item: '',
  payment: 'UPI',
  upiApp: 'GPay',
  when: '',
  splitOn: false,
  split: [],
  splitName: '',
  splitEqual: true,
  splitMine: '',
}

const splitDraft = (d: Draft): SplitDraft => ({
  on: d.splitOn === true,
  equal: d.splitEqual !== false,
  people: d.split ?? [],
  pending: d.splitName ?? '',
  mine: d.splitMine ?? '',
})

/** An entry's payment as one of today's options (older entries used the full card names). */
function paymentOption(payment: string | undefined, fallback: PaymentMethod): PaymentMethod {
  if (payment && (PAYMENT_METHODS as readonly string[]).includes(payment)) return payment as PaymentMethod
  if (payment && /credit/i.test(payment)) return 'Credit Card'
  if (payment && /debit/i.test(payment)) return 'Debit Card'
  return fallback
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
  const formRef = useRef<HTMLFormElement>(null)
  const editing = draft.editing
  // What the last save was, for its confirmation: the form is back in "add" mode by the time it shows.
  const [lastSave, setLastSave] = useState<'add' | 'update'>('add')

  const amount = parseAmount(draft.amount)
  const amountInvalid = draft.amount !== '' && amount === null
  const split = planSplit(splitDraft(draft), amount)

  useEffect(() => {
    // Wait a frame: the panel was hidden until this render.
    if (focusToken && hasFinePointer()) requestAnimationFrame(() => amountRef.current?.focus({ preventScroll: true }))
  }, [focusToken])

  const update = (patch: Partial<Draft>) => {
    setDraft((d) => ({ ...d, ...patch, id: undefined })) // edited → a new entry, not a retry
    submit.clearError()
  }

  /** Fills the form with an entry from the list; the button then updates it instead of adding. */
  function startEdit(e: ExpenseEntry) {
    if (!e.id) return
    const time = /^\d{2}:\d{2}$/.test(e.time) ? e.time : '00:00'
    const at = fromLocalInput(`${toLocalInput(view.date).slice(0, 10)}T${time}`) ?? view.date
    const full = e.fullAmount ?? e.amount
    // Split equally if every share is the equal one; otherwise show the amounts it was split by.
    const equal = !e.split || e.split.every((p) => p.share === equalShare(full, e.split!.length))
    setDraft({
      amount: formatAmountInput(String(full)),
      splitOn: (e.split?.length ?? 0) > 0,
      splitEqual: equal,
      split:
        e.split?.map(
          (p): Person => ({
            name: p.name,
            repaid: p.repaid,
            ...(p.repaidOn ? { repaidOn: p.repaidOn } : {}),
            ...(equal ? {} : { share: formatAmountInput(String(p.share)) }),
          }),
        ) ?? [],
      splitName: '',
      splitMine: '',
      category: (CATEGORIES as readonly string[]).includes(e.category) ? (e.category as Category) : 'Other',
      item: e.item,
      payment: paymentOption(e.payment, draft.payment),
      upiApp: e.upiApp && (UPI_APPS as readonly string[]).includes(e.upiApp) ? (e.upiApp as UpiApp) : draft.upiApp,
      when: toLocalInput(at),
      editing: { id: e.id, day: view.day, auto: e.auto === true, item: e.item || e.category, previousWhen: draft.editing?.previousWhen ?? draft.when },
    })
    submit.clearError()
    formRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' })
    if (hasFinePointer()) amountRef.current?.focus({ preventScroll: true })
  }

  /** Back to adding, with the date pill as it was before editing started. */
  function stopEditing(d: Draft) {
    setDraft({ ...EMPTY, payment: d.payment, upiApp: d.upiApp, when: d.editing?.previousWhen ?? d.when })
    submit.clearError()
  }

  async function onSubmit(e: FormEvent) {
    e.preventDefault()
    if (amount === null) {
      amountRef.current?.focus()
      return
    }
    if (when.future || split.issue) return
    if (editing) {
      // An autopay/subscription entry needs a new id (its own stays behind as the "removed" marker).
      const id = editing.auto ? (draft.id ?? crypto.randomUUID()) : editing.id
      setDraft((d) => ({ ...d, id }))
      setLastSave('update')
      const saved = await submit.run(async () => {
        setData(
          await updateExpense({
            id,
            originalId: editing.id,
            originalDay: fromDayKey(editing.day),
            amount,
            category: draft.category,
            item: draft.item,
            payment: draft.payment,
            upiApp: draft.payment === 'UPI' ? draft.upiApp : undefined,
            at: when.picked ?? undefined,
            split: split.people,
          }),
        )
      })
      if (saved) stopEditing(draft)
      return
    }
    const id = draft.id ?? crypto.randomUUID()
    setDraft((d) => ({ ...d, id }))
    setLastSave('add')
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
          split: split.people,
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
        <form ref={formRef} onSubmit={onSubmit} noValidate aria-label={editing ? 'Edit expense' : 'Add expense'} className="scroll-mt-4 space-y-4">
          {editing && (
            <div className="animate-rise -mx-1 -mt-1 flex items-center justify-between gap-3 rounded-xl bg-accent-soft px-3 py-2">
              <p className="min-w-0 truncate text-sm text-ink">
                <PencilSimple size={14} weight="bold" className="mr-1.5 inline -translate-y-px text-accent" aria-hidden />
                Editing “{editing.item}”
              </p>
              <button
                type="button"
                onClick={() => stopEditing(draft)}
                className="flex h-8 shrink-0 items-center gap-1 rounded-full px-2.5 text-sm text-ink-soft transition-colors hover:text-ink"
              >
                <X size={14} weight="bold" aria-hidden />
                Cancel
              </button>
            </div>
          )}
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
                    {m}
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

          <SplitField draft={splitDraft(draft)} plan={split} amount={amount} onChange={(patch) => update(patch)} />

          <div>
            <SubmitButton
              state={submit.state}
              label={editing ? 'Update expense' : 'Add expense'}
              savedLabel={lastSave === 'update' ? 'Updated in Excel' : 'Added to Excel'}
              disabled={amount === null || when.future || split.issue !== null}
            />
            {submit.error && <ErrorNote message={submit.error} />}
          </div>
        </form>
      </Card>

      <section aria-label="Totals" className="animate-rise pt-2 [animation-delay:90ms]">
        <BigFigure label={`spent ${view.when}`} status={status}>
          <AnimatedNumber value={data?.todayTotal ?? 0} format={formatINR} />
        </BigFigure>
      </section>

      <BalanceSection now={now} refreshKey={loadError ?? data?.day} onAuthLost={onAuthLost} />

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
                className={`animate-rise flex items-center justify-between gap-3 border-b border-line py-3.5 transition-colors last:border-b-0 ${
                  editing?.id === e.id ? '-mx-2 rounded-xl bg-accent-soft px-2' : ''
                }`}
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
                    <span className="shrink-0 font-mono text-xs tabular">{e.auto ? 'Auto' : e.time}</span>
                  </p>
                  {e.split && e.fullAmount !== undefined && (
                    <p className="mt-0.5 truncate text-[13px] text-muted">
                      Split {e.split.length + 1} ways ·{' '}
                      {stillOwed(e.split) > 0 ? `${formatINR(stillOwed(e.split))} to get back` : 'all paid back'}
                    </p>
                  )}
                </div>
                <div className="flex shrink-0 items-center gap-2">
                  <p className="font-serif text-[22px] tracking-[-0.01em] tabular">{formatINR(Number(e.amount) || 0)}</p>
                  {e.id && (
                    <button
                      type="button"
                      aria-label={`Edit ${e.item || e.category} ${formatINR(Number(e.amount) || 0)}`}
                      aria-pressed={editing?.id === e.id}
                      onClick={() => startEdit(e)}
                      className="grid size-9 shrink-0 place-items-center rounded-full text-faint transition-colors hover:bg-line/60 hover:text-ink active:scale-95 aria-pressed:text-accent"
                    >
                      <PencilSimple size={17} aria-hidden />
                    </button>
                  )}
                  {e.id && (
                    <DeleteButton
                      label={`${e.item || e.category} ${formatINR(Number(e.amount) || 0)}`}
                      onDelete={async () => {
                        const ok = await remove.run(e.id!)
                        if (ok && editing?.id === e.id) stopEditing(draft) // it's gone: nothing left to edit
                        return ok
                      }}
                    />
                  )}
                </div>
              </li>
            ))}
          </ul>
        )}
      </section>

      <OwedSection refreshKey={data} onChanged={retry} onAuthLost={onAuthLost} />

      <IncomeSection onAuthLost={onAuthLost} />

      <SubscriptionsSection onChanged={retry} onAuthLost={onAuthLost} />
    </div>
  )
}

const pillClass =
  'flex h-8 items-center rounded-full border border-line px-3 text-[13px] text-ink-soft transition-[background-color,border-color,color,transform] duration-200 ease-out-soft select-none peer-checked:border-ink peer-checked:bg-ink peer-checked:text-paper peer-focus-visible:outline-2 peer-focus-visible:outline-offset-2 peer-focus-visible:outline-accent hover:border-line-strong active:scale-95'
