import { useEffect, useRef, type FormEvent } from 'react'
import { Receipt } from '@phosphor-icons/react'
import { useDayData } from '../hooks/useDayData'
import { focusAfterSave, hasFinePointer } from '../lib/pointer'
import { useDraft } from '../hooks/useDraft'
import { useSubmit } from '../hooks/useSubmit'
import { formatAmountInput, formatINR, parseAmount } from '../lib/money'
import { describeError } from '../services/graphClient'
import { addExpense, CATEGORIES, loadExpenses, type Category } from '../services/expenses'
import {
  AnimatedNumber,
  BigFigure,
  Card,
  EmptyState,
  ErrorNote,
  FieldLabel,
  LoadError,
  SectionTitle,
  SubmitButton,
  TodayHeading,
  textInputClass,
} from './ui'

interface Props {
  /** Changes when this panel is opened by click/tap (or first load): move focus to the first field. */
  focusToken: number
  day: string
  dateLabel: string
  onAuthLost: () => void
}

interface Draft {
  amount: string
  category: Category
  item: string
  /** Idempotency id of the entry being saved. Kept with the draft (sessionStorage) so a retry —
   * even after a sign-in redirect — can never record the same expense twice. */
  id?: string
}
const EMPTY: Draft = { amount: '', category: 'Food', item: '' }

export function ExpensesView({ focusToken, day, dateLabel, onAuthLost }: Props) {
  const { data, setData, error: loadError, loading, retry } = useDayData(loadExpenses, day, onAuthLost)
  const [draft, setDraft] = useDraft<Draft>('expense', EMPTY)
  const submit = useSubmit('expense', onAuthLost)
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
    const id = draft.id ?? crypto.randomUUID()
    setDraft((d) => ({ ...d, id }))
    const saved = await submit.run(async () => {
      setData(await addExpense({ id, amount, category: draft.category, item: draft.item }))
    })
    if (saved) {
      setDraft(EMPTY)
      focusAfterSave(amountRef.current)
    }
  }

  const entries = data ? [...data.entries].reverse() : []

  return (
    <div className="space-y-6">
      <TodayHeading date={dateLabel}>
        <BigFigure label="spent today" loading={loading}>
          <AnimatedNumber value={data?.todayTotal ?? 0} format={formatINR} />
        </BigFigure>
        <div className="mt-4 flex items-baseline justify-between border-t border-line pt-3 text-sm">
          <span className="text-muted">This month</span>
          <span className="font-medium tabular" data-testid="month-total">
            <AnimatedNumber value={data?.monthTotal ?? 0} format={formatINR} />
          </span>
        </div>
        {loadError !== null && !loading && <LoadError message={describeError(loadError)} onRetry={retry} />}
        {data?.detailsInvalid && (
          <ErrorNote message="Today's Excel data couldn't be read because the Details cell contains invalid JSON. Fix that cell in Excel — Daybook won't overwrite it." />
        )}
      </TodayHeading>

      <Card className="animate-rise [animation-delay:60ms]">
        <form onSubmit={onSubmit} noValidate aria-label="Add expense" className="space-y-4">
          <div>
            <FieldLabel
              htmlFor="amount"
              hint={
                amountInvalid && (
                  <span id="amount-error" className="text-xs text-danger">
                    Enter an amount above ₹0
                  </span>
                )
              }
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
          </div>

          <fieldset>
            <legend className="eyebrow mb-2">Category</legend>
            <div className="flex flex-wrap gap-2">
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
                  <span className="flex h-10 items-center rounded-full border border-line px-3.5 text-sm text-ink-soft transition-[background-color,border-color,color,transform] duration-200 ease-out-soft select-none peer-checked:border-ink peer-checked:bg-ink peer-checked:text-paper peer-focus-visible:outline-2 peer-focus-visible:outline-offset-2 peer-focus-visible:outline-accent hover:border-line-strong active:scale-95">
                    {c}
                  </span>
                </label>
              ))}
            </div>
          </fieldset>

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
            <SubmitButton state={submit.state} label="Add expense" disabled={amount === null} />
            {submit.error && <ErrorNote message={submit.error} />}
          </div>
        </form>
      </Card>

      <section aria-labelledby="expense-activity" className="animate-rise [animation-delay:120ms]">
        <SectionTitle aside={entries.length > 0 ? `${entries.length} ${entries.length === 1 ? 'entry' : 'entries'}` : undefined}>
          <span id="expense-activity">Today’s activity</span>
        </SectionTitle>
        {entries.length === 0 ? (
          !loading && (
            <EmptyState
              icon={<Receipt size={20} aria-hidden />}
              title="No expenses yet today."
              body="When you spend something, note it above. It takes a few seconds."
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
                  <p className="mt-0.5 flex items-center gap-2 text-[13px] text-muted">
                    <span>{e.category}</span>
                    <span className="size-0.5 rounded-full bg-faint" aria-hidden />
                    <span className="font-mono text-xs tabular">{e.time}</span>
                  </p>
                </div>
                <p className="shrink-0 font-serif text-[22px] tracking-[-0.01em] tabular">{formatINR(Number(e.amount) || 0)}</p>
              </li>
            ))}
          </ul>
        )}
      </section>
    </div>
  )
}
