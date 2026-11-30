import { useEffect, useState, type ReactNode } from 'react'
import { CaretLeft, CaretRight } from '@phosphor-icons/react'
import { formatDuration } from '../lib/duration'
import { formatINR } from '../lib/money'
import { CATEGORIES } from '../services/expenses'
import { describeError, isGraphError } from '../services/graphClient'
import {
  loadSummary,
  nextPeriod,
  periodLabel,
  previousPeriod,
  type ExpenseSummary,
  type IncomeSummary,
  type MoneySummary,
  type MonthMoney,
  type Period,
  type StudySummary,
  type Summary,
} from '../services/summary'
import { compactINR, compactMinutes } from '../lib/chartFormat'
import { BarList, ChartCard, ColumnChart, Delta, Donut, StatTile, type Segment } from './charts'
import { LoadError, Skeleton } from './ui'

/**
 * Each category keeps one chart color everywhere (its slot in the fixed order). Other, the
 * catch-all, takes the neutral "rest" color. Health and Casual, added later, have the ninth and tenth slots; bars and the
 * legend always carry the category's name, so color is never the only cue.
 */
const categoryColor = (category: string) => {
  const i = (CATEGORIES as readonly string[]).indexOf(category)
  return i === -1 || category === 'Other' ? 'var(--series-rest)' : `var(--series-${i + 1})`
}
/** A donut reads well up to six slices; the smallest of the rest fold into one. */
const MAX_SLICES = 6

function currentPeriod(kind: Period['kind'], now = new Date()): Period {
  return kind === 'month' ? { kind, year: now.getFullYear(), month: now.getMonth() } : { kind, year: now.getFullYear() }
}
const isAfterNow = (p: Period, now = new Date()) =>
  p.kind === 'year' ? p.year > now.getFullYear() : p.year * 12 + p.month > now.getFullYear() * 12 + now.getMonth()

/** "Sep" for a month, "2025" for a year: the comparison label. */
const shortPeriod = (p: Period) => (p.kind === 'month' ? periodLabel(p).slice(0, 3) : periodLabel(p))
/** "Oct 2026" / "2026": short enough that the hero card's label and switch share one line. */
const cardPeriod = (p: Period) => (p.kind === 'month' ? `${periodLabel(p).slice(0, 3)} ${p.year}` : periodLabel(p))

export function SummaryView({ active, onAuthLost }: { active: boolean; onAuthLost: () => void }) {
  const [period, setPeriod] = useState<Period>(() => currentPeriod('month'))
  const [view, setView] = useState<'expenses' | 'study'>('expenses')
  const [withSavings, setWithSavings] = useState(false)
  // One request per period (and per Retry); `result` says which request it answers, so "loading"
  // is simply "the latest request hasn't answered yet". The last good summary stays on screen.
  const [attempt, setAttempt] = useState(0)
  const [result, setResult] = useState<{ key: string; error: unknown } | null>(null)
  const [data, setData] = useState<Summary | null>(null)
  const key = `${periodLabel(period)}#${attempt}`

  useEffect(() => {
    if (!active) return
    let cancelled = false
    loadSummary(period).then(
      (s) => {
        if (cancelled) return
        setData(s)
        setResult({ key, error: null })
      },
      (e: unknown) => {
        if (cancelled) return
        setResult({ key, error: e })
        if (isGraphError(e, 'auth')) onAuthLost()
      },
    )
    return () => {
      cancelled = true
    }
    // `key` covers `period` and Retry; reopening the tab (`active`) refreshes quietly.
  }, [active, key, period, onAuthLost])

  const loading = result?.key !== key
  const error = loading ? null : result.error

  // Month -> Year keeps the year; Year -> Month opens this month in the current year, else December.
  const setKind = (kind: Period['kind']) =>
    setPeriod((p) => {
      if (p.kind === kind) return p
      if (kind === 'year') return { kind, year: p.year }
      const now = new Date()
      return { kind, year: p.year, month: p.year === now.getFullYear() ? now.getMonth() : 11 }
    })
  const next = nextPeriod(period)
  const prevLabel = shortPeriod(previousPeriod(period))
  // Same period as what's on screen: keep the previous render, dimmed, instead of flashing skeletons.
  const shown = data && data.period.kind === period.kind ? data : null
  const stale = loading || (shown !== null && periodLabel(shown.period) !== periodLabel(period))

  return (
    <div className="space-y-5">
      <header className="animate-rise space-y-3">
        <div className="flex items-center justify-between gap-3">
          <p className="eyebrow">Summary</p>
          <Segmented
            label="Period"
            size="sm"
            value={period.kind}
            options={[
              ['month', 'Month'],
              ['year', 'Year'],
            ]}
            onChange={setKind}
          />
        </div>
        <div className="flex items-center justify-between gap-2">
          <button
            type="button"
            aria-label={`Previous ${period.kind}`}
            onClick={() => setPeriod(previousPeriod(period))}
            className="grid size-10 shrink-0 place-items-center rounded-full border border-line bg-card/60 text-ink-soft transition-colors hover:border-line-strong hover:text-ink active:scale-95"
          >
            <CaretLeft size={16} weight="bold" aria-hidden />
          </button>
          <h2 className="min-w-0 truncate text-center font-serif text-[2rem] leading-none tracking-[-0.01em]" aria-live="polite">
            {periodLabel(period)}
          </h2>
          <button
            type="button"
            aria-label={`Next ${period.kind}`}
            disabled={isAfterNow(next)}
            onClick={() => setPeriod(next)}
            className="grid size-10 shrink-0 place-items-center rounded-full border border-line bg-card/60 text-ink-soft transition-colors hover:border-line-strong hover:text-ink active:scale-95 disabled:opacity-30 disabled:active:scale-100"
          >
            <CaretRight size={16} weight="bold" aria-hidden />
          </button>
        </div>
        <Segmented
          label="Show"
          stretch
          value={view}
          options={[
            ['expenses', 'Expenses'],
            ['study', 'Study'],
          ]}
          onChange={setView}
        />
      </header>

      {error !== null && <LoadError message={describeError(error)} onRetry={() => setAttempt((n) => n + 1)} />}

      {!shown ? (
        error === null && <SummarySkeleton />
      ) : (
        <div className={`space-y-4 transition-opacity duration-200 ${stale ? 'opacity-50' : ''}`} aria-busy={stale}>
          {view === 'expenses' ? (
            <ExpensesSummary
              s={withSavings ? shown.expenses : shown.spending}
              withSavings={withSavings}
              onToggleSavings={() => setWithSavings((v) => !v)}
              period={shown.period}
              prevLabel={prevLabel}
              income={shown.income}
              money={shown.money}
            />
          ) : (
            <StudySummaryView s={shown.study} period={shown.period} prevLabel={prevLabel} />
          )}
        </div>
      )}
    </div>
  )
}

function Segmented<T extends string>({ label, value, options, onChange, size = 'md', stretch = false }: {
  label: string
  value: T
  options: [T, string][]
  onChange: (v: T) => void
  size?: 'sm' | 'md'
  stretch?: boolean
}) {
  return (
    <div role="radiogroup" aria-label={label} className={`${stretch ? 'grid grid-flow-col auto-cols-fr' : 'flex'} rounded-full border border-line bg-card/60 p-0.5`}>
      {options.map(([v, text]) => (
        <button
          key={v}
          type="button"
          role="radio"
          aria-checked={value === v}
          onClick={() => onChange(v)}
          className={`${size === 'sm' ? 'h-7 px-3 text-[13px]' : 'h-9 px-4 text-sm'} rounded-full transition-colors duration-200 ${value === v ? 'bg-ink text-paper' : 'text-muted hover:text-ink'}`}
        >
          {text}
        </button>
      ))}
    </div>
  )
}

function HeroCard({ label, value, delta, action, children }: { label: string; value: string; delta: ReactNode; action?: ReactNode; children?: ReactNode }) {
  return (
    <section className="animate-rise rounded-2xl border border-line bg-card p-5">
      <div className="flex flex-wrap items-center justify-between gap-x-3 gap-y-2">
        <p className="text-sm text-muted">{label}</p>
        {action}
      </div>
      <p className="mt-2 text-[2.75rem] leading-none font-semibold tracking-[-0.03em] text-ink">{value}</p>
      <p className="mt-3 inline-flex rounded-full bg-paper px-2.5 py-1 text-xs text-ink-soft">{delta}</p>
      {children}
    </section>
  )
}

/** On/off switch (role=switch) styled for the hero card. */
function Switch({ label, checked, onChange }: { label: string; checked: boolean; onChange: () => void }) {
  return (
    <button type="button" role="switch" aria-checked={checked} onClick={onChange} className="flex shrink-0 items-center gap-2 text-xs text-muted">
      {label}
      <span className={`relative h-5 w-9 rounded-full transition-colors duration-200 ${checked ? 'bg-ink' : 'bg-line-strong'}`} aria-hidden>
        <span className={`absolute top-0.5 left-0.5 size-4 rounded-full bg-card shadow-sm transition-transform duration-200 ease-out-soft ${checked ? 'translate-x-4' : ''}`} />
      </span>
    </button>
  )
}

/** Spent vs saved as one thin two-part bar, with a legend that carries the values. */
function SplitBar({ spent, saved }: { spent: number; saved: number }) {
  const total = spent + saved
  if (saved <= 0 || total <= 0) return null
  const spentPct = (spent / total) * 100
  return (
    <div className="mt-5">
      <div className="flex h-2 gap-[2px] overflow-hidden rounded-full" aria-hidden>
        {spent > 0 && <span className="h-full rounded-l-full" style={{ width: `${spentPct}%`, background: 'var(--series-1)' }} />}
        <span className={`h-full flex-1 ${spent > 0 ? 'rounded-r-full' : 'rounded-full'}`} style={{ background: 'var(--series-3)' }} />
      </div>
      <dl className="mt-2.5 flex flex-wrap gap-x-5 gap-y-1 text-xs">
        <div className="flex items-center gap-1.5">
          <span className="size-2 rounded-[2px]" style={{ background: 'var(--series-1)' }} aria-hidden />
          <dt className="text-muted">Spent</dt>
          <dd className="font-medium text-ink tabular">{formatINR(spent)}</dd>
        </div>
        <div className="flex items-center gap-1.5">
          <span className="size-2 rounded-[2px]" style={{ background: 'var(--series-3)' }} aria-hidden />
          <dt className="text-muted">Saved</dt>
          <dd className="font-medium text-ink tabular">{formatINR(saved)}</dd>
        </div>
      </dl>
    </div>
  )
}

/** Mean of the buckets that have happened (days so far this month, months so far this year). */
const averageOf = (buckets: { value: number; future?: boolean }[]) => {
  const past = buckets.filter((b) => !b.future)
  return past.length ? past.reduce((a, b) => a + b.value, 0) / past.length : 0
}

function ExpensesSummary({ s, withSavings, onToggleSavings, period, prevLabel, income, money }: {
  s: ExpenseSummary
  withSavings: boolean
  onToggleSavings: () => void
  period: Period
  prevLabel: string
  income: IncomeSummary
  money: MoneySummary
}) {
  const by = period.kind === 'month' ? 'day' : 'month'
  const what = withSavings ? 'Spent and saved' : 'Spent'
  const cats = s.byCategory.filter((c) => c.amount > 0).sort((a, b) => b.amount - a.amount)
  const slices: Segment[] = cats.slice(0, MAX_SLICES - (cats.length > MAX_SLICES ? 1 : 0)).map((c) => ({
    key: c.category,
    label: c.category,
    value: c.amount,
    color: categoryColor(c.category),
  }))
  if (cats.length > MAX_SLICES) {
    const rest = cats.slice(MAX_SLICES - 1)
    slices.push({ key: 'rest', label: `${rest.length} more`, value: rest.reduce((a, c) => a + c.amount, 0), color: 'var(--series-rest)' })
  }
  const pct = (n: number) => (s.total ? `${Math.round((n / s.total) * 100)}%` : '')
  const payments = s.byPayment.filter((p) => p.amount > 0 || p.method !== 'Not recorded')

  return (
    <>
      <HeroCard
        label={`${what} in ${cardPeriod(period)}`}
        value={formatINR(s.total)}
        delta={<Delta now={s.total} before={s.previousTotal} label={prevLabel} />}
        action={<Switch label="Savings" checked={withSavings} onChange={onToggleSavings} />}
      >
        <SplitBar spent={s.spent} saved={s.saved} />
      </HeroCard>

      <MoneyCard money={money} period={period} />

      <div className="grid grid-cols-3 gap-2">
        <StatTile label="Per day" value={compactINR(s.perDay)} note="average" />
        <StatTile label="Biggest day" value={s.biggest ? compactINR(s.biggest.value) : '–'} note={s.biggest?.title.replace(/^\w+, /, '')} />
        <StatTile label="Entries" value={String(s.entries)} note={`${s.activeDays} ${s.activeDays === 1 ? 'day' : 'days'}`} />
      </div>

      {(income.total > 0 || (income.previousTotal ?? 0) > 0) && (
        <ChartCard
          title={`Extra income in ${cardPeriod(period)}`}
          subtitle={<Delta now={income.total} before={income.previousTotal} label={prevLabel} upIsGood />}
        >
          <p className="font-serif text-[2rem] leading-none tracking-[-0.02em] text-ink tabular">{formatINR(income.total)}</p>
          <p className="mt-1.5 mb-3 text-xs text-muted">
            {income.deducted > 0 ? `kept of ${formatINR(income.received)} received · ${formatINR(income.deducted)} passed on` : 'received'}
          </p>
          {income.bySource.length > 0 && (
            <BarList
              rows={income.bySource.map((x) => ({ key: x.source, label: x.source, value: x.amount, color: 'var(--chart-good)' }))}
              format={formatINR}
            />
          )}
        </ChartCard>
      )}

      <ChartCard
        title={`${what} by ${by}`}
        subtitle={period.kind === 'month' ? 'Tap a bar for the day' : 'Tap a bar for the month'}
        table={{ columns: [by === 'day' ? 'Day' : 'Month', 'Amount'], rows: s.overTime.filter((b) => !b.future).map((b) => [b.title, formatINR(b.value)]) }}
      >
        <ColumnChart
          columns={s.overTime}
          format={formatINR}
          axisFormat={compactINR}
          average={averageOf(s.overTime)}
          ariaLabel={`${what} by ${by} in ${periodLabel(period)}`}
        />
      </ChartCard>

      <ChartCard title="Where it went" subtitle="By category">
        {cats.length === 0 ? (
          <p className="py-4 text-center text-sm text-muted">Nothing recorded for {periodLabel(period)}.</p>
        ) : (
          <div className="space-y-5">
            <Donut segments={slices} centerTop={formatINR(s.total)} centerBottom={`${cats.length} ${cats.length === 1 ? 'category' : 'categories'}`} format={formatINR} />
            {/* The list is the legend and the labels: every category with its color, amount and share. */}
            <BarList
              rows={cats.map((c) => ({ key: c.category, label: c.category, value: c.amount, color: categoryColor(c.category), note: pct(c.amount) }))}
              format={formatINR}
            />
            {cats.length < s.byCategory.length && (
              <p className="text-xs text-muted">
                Nothing on {s.byCategory.filter((c) => c.amount <= 0).map((c) => c.category).join(', ')}.
              </p>
            )}
          </div>
        )}
      </ChartCard>

      {/* minmax(0,1fr): a chart never pushes its card wider than the screen. */}
      <div className="grid grid-cols-[minmax(0,1fr)] gap-4 sm:grid-cols-2 [&>*]:min-w-0">
      <ChartCard title="How you paid">
        <BarList
          rows={payments.map((p) => ({ key: p.method, label: p.method, value: p.amount, note: p.amount ? pct(p.amount) : undefined }))}
          format={formatINR}
          emptyText={`No payments recorded for ${periodLabel(period)}.`}
        />
      </ChartCard>

      <ChartCard
        title="By weekday"
        subtitle="Average per day"
        table={{ columns: ['Weekday', 'Average'], rows: s.byWeekday.map((d) => [d.label, formatINR(Math.round(d.value))]) }}
      >
        <ColumnChart
          columns={s.byWeekday.map((d) => ({ label: d.label, title: `Average ${d.label}`, value: d.value }))}
          format={(n) => formatINR(Math.round(n))}
          axisFormat={compactINR}
          height={150}
          ariaLabel="Average spending per weekday"
        />
      </ChartCard>
      </div>

      <ChartCard title="Biggest expenses">
        {s.top.length === 0 ? (
          <p className="py-4 text-center text-sm text-muted">Nothing recorded for {periodLabel(period)}.</p>
        ) : (
          <ol className="divide-y divide-line">
            {s.top.map((t, i) => (
              <li key={i} className="flex items-center justify-between gap-3 py-2.5">
                <div className="flex min-w-0 items-center gap-2.5">
                  <span className="size-2.5 shrink-0 rounded-[3px]" style={{ background: categoryColor(t.category) }} aria-hidden />
                  <div className="min-w-0">
                    <p className="truncate text-sm text-ink">{t.item}</p>
                    <p className="text-xs text-muted">
                      {t.category} · {t.date}
                    </p>
                  </div>
                </div>
                <p className="shrink-0 text-sm font-medium text-ink tabular">{formatINR(t.amount)}</p>
              </li>
            ))}
          </ol>
        )}
      </ChartCard>

      {s.unreadableDays > 0 && (
        <p className="text-xs text-muted">
          {s.unreadableDays} {s.unreadableDays === 1 ? 'day has' : 'days have'} a Details cell Daybook can't read; their totals are counted, their entries aren't listed.
        </p>
      )}
    </>
  )
}

const MONEY_COLORS = { spent: 'var(--series-1)', unlogged: 'var(--series-rest)', left: 'var(--chart-good)' }

/** Spent | not logged | left, as one bar out of what you had. Overspent fills it with spending. */
function MoneyBar({ m, thin = false }: { m: MonthMoney; thin?: boolean }) {
  const parts = [
    { key: 'spent', value: m.spent, color: MONEY_COLORS.spent },
    { key: 'unlogged', value: m.unlogged, color: MONEY_COLORS.unlogged },
    { key: 'left', value: Math.max(0, m.left), color: MONEY_COLORS.left },
  ].filter((p) => p.value > 0)
  const total = parts.reduce((a, p) => a + p.value, 0)
  return (
    <div className={`flex ${thin ? 'h-2' : 'h-3'} gap-[2px] overflow-hidden rounded-full bg-[var(--chart-grid)]`} aria-hidden>
      {parts.map((p) => (
        <span key={p.key} className="h-full first:rounded-l-full last:rounded-r-full transition-[width] duration-500 ease-out-soft" style={{ width: `${(p.value / total) * 100}%`, background: p.color }} />
      ))}
    </div>
  )
}

function MoneyLegend({ m }: { m: MonthMoney }) {
  const items = [
    { label: 'Spent', value: m.spent, color: MONEY_COLORS.spent },
    ...(m.unlogged > 0 ? [{ label: 'Not logged', value: m.unlogged, color: MONEY_COLORS.unlogged }] : []),
    { label: m.leftIs === 'actual' ? 'Left' : 'Can spend', value: m.left, color: MONEY_COLORS.left },
  ]
  return (
    <dl className="mt-2.5 flex flex-wrap gap-x-5 gap-y-1 text-xs">
      {items.map((x) => (
        <div key={x.label} className="flex items-center gap-1.5">
          <span className="size-2 rounded-[2px]" style={{ background: x.color }} aria-hidden />
          <dt className="text-muted">{x.label}</dt>
          <dd className={`font-medium tabular ${x.value < 0 ? 'text-danger' : 'text-ink'}`}>{formatINR(x.value)}</dd>
        </div>
      ))}
    </dl>
  )
}

/**
 * What you had (starting balance + extra income), what you spent, and what's left: for the month,
 * or month by month for a year. Only months with a starting balance are shown.
 */
function MoneyCard({ money, period }: { money: MoneySummary; period: Period }) {
  if (period.kind === 'month') {
    const m = money.months[0]
    if (!m) {
      return (
        <p className="animate-rise rounded-2xl border border-dashed border-line-strong px-4 py-3.5 text-sm text-muted">
          No starting balance for {periodLabel(period)}. Tick <span className="text-ink">Salary credited?</span> on the Expenses tab on the last day of the
          month to see what you had, spent and have left.
        </p>
      )
    }
    const running = m.leftIs === 'estimate' && m.daysLeft > 0
    const leftLabel = m.leftIs === 'actual' ? 'Left at month end' : running ? 'You can still spend' : 'Left, by your entries'
    return (
      <ChartCard
        title={`Money in ${cardPeriod(period)}`}
        subtitle={m.leftIs === 'actual' ? 'Left is the bank balance you typed on the last day' : 'Left is what you had minus what you logged'}
      >
        <p className="text-xs text-muted">{leftLabel}</p>
        <p className={`mt-1 font-serif text-[2.5rem] leading-none tracking-[-0.02em] tabular ${m.left < 0 ? 'text-danger' : 'text-ink'}`}>{formatINR(m.left)}</p>
        <p className="mt-1.5 mb-4 text-xs text-muted">
          of {formatINR(m.had)} you had
          {running && m.left > 0 ? ` · about ${formatINR(Math.floor(m.left / m.daysLeft))} a day for ${m.daysLeft} ${m.daysLeft === 1 ? 'day' : 'days'}` : ''}
          {m.left < 0 ? ' · more than you had' : ''}
        </p>
        <MoneyBar m={m} />
        <MoneyLegend m={m} />
        <dl className="mt-4 divide-y divide-line border-t border-line text-sm">
          <div className="flex justify-between gap-3 py-2">
            <dt className="text-muted">Bank balance + salary</dt>
            <dd className="text-ink tabular">{formatINR(m.start)}</dd>
          </div>
          {m.extra > 0 && (
            <div className="flex justify-between gap-3 py-2">
              <dt className="text-muted">Extra income</dt>
              <dd className="text-ink tabular">+{formatINR(m.extra)}</dd>
            </div>
          )}
          <div className="flex justify-between gap-3 py-2 font-medium">
            <dt className="text-ink-soft">You had</dt>
            <dd className="text-ink tabular">{formatINR(m.had)}</dd>
          </div>
        </dl>
      </ChartCard>
    )
  }

  if (money.months.length === 0) return null
  const sum = (of: (m: MonthMoney) => number) => money.months.reduce((a, m) => a + of(m), 0)
  return (
    <ChartCard
      title={`Money in ${period.year}`}
      subtitle={`Had ${formatINR(sum((m) => m.had))} · spent ${formatINR(sum((m) => m.spent))}`}
      table={{ columns: ['Month', 'Had · Spent · Left'], rows: money.months.map((m) => [m.title, `${formatINR(m.had)} · ${formatINR(m.spent)} · ${formatINR(m.left)}`]) }}
    >
      <ul className="space-y-3.5">
        {money.months.map((m) => (
          <li key={m.month}>
            <div className="mb-1 flex items-baseline justify-between gap-3 text-sm">
              <span className="text-ink-soft">{m.title.split(' ')[0]}</span>
              <span className="shrink-0 tabular">
                <span className={m.left < 0 ? 'text-danger' : 'text-ink'}>{formatINR(m.left)}</span>
                <span className="ml-1.5 text-xs text-muted">left of {formatINR(m.had)}</span>
              </span>
            </div>
            <MoneyBar m={m} thin />
          </li>
        ))}
      </ul>
      <dl className="mt-3 flex flex-wrap gap-x-5 gap-y-1 text-xs">
        {[
          ['Spent', MONEY_COLORS.spent],
          ['Not logged', MONEY_COLORS.unlogged],
          ['Left', MONEY_COLORS.left],
        ].map(([label, color]) => (
          <div key={label} className="flex items-center gap-1.5">
            <span className="size-2 rounded-[2px]" style={{ background: color }} aria-hidden />
            <dt className="text-muted">{label}</dt>
          </div>
        ))}
      </dl>
    </ChartCard>
  )
}

function StudySummaryView({ s, period, prevLabel }: { s: StudySummary; period: Period; prevLabel: string }) {
  const by = period.kind === 'month' ? 'day' : 'month'
  const shownTopics = s.topics.slice(0, 8)
  const restTopics = s.topics.slice(8)
  return (
    <>
      <HeroCard
        label={`Studied in ${cardPeriod(period)}`}
        value={formatDuration(s.minutes)}
        delta={<Delta now={s.minutes} before={s.previousMinutes} label={prevLabel} upIsGood />}
      />

      <div className="grid grid-cols-3 gap-2">
        <StatTile label="Days" value={String(s.activeDays)} note={s.activeDays ? `${formatDuration(s.perActiveDay)} each` : 'studied'} />
        <StatTile label="Sessions" value={String(s.sessions)} />
        <StatTile label="Best streak" value={String(s.longestStreak)} note={s.longestStreak === 1 ? 'day' : 'days'} />
      </div>

      <ChartCard
        title={`Study time by ${by}`}
        subtitle={period.kind === 'month' ? 'Tap a bar for the day' : 'Tap a bar for the month'}
        table={{ columns: [by === 'day' ? 'Day' : 'Month', 'Time'], rows: s.overTime.filter((b) => !b.future).map((b) => [b.title, formatDuration(b.value)]) }}
      >
        <ColumnChart
          columns={s.overTime}
          format={formatDuration}
          axisFormat={compactMinutes}
          average={averageOf(s.overTime)}
          ariaLabel={`Study time by ${by} in ${periodLabel(period)}`}
        />
      </ChartCard>

      <ChartCard title="Topics" subtitle={s.topics.length ? `${s.topics.length} ${s.topics.length === 1 ? 'topic' : 'topics'}` : undefined}>
        <BarList
          rows={[
            ...shownTopics.map((t) => ({ key: t.topic, label: t.topic, value: t.minutes })),
            ...(restTopics.length
              ? [{ key: 'rest', label: `${restTopics.length} more`, value: restTopics.reduce((a, t) => a + t.minutes, 0) }]
              : []),
          ]}
          format={formatDuration}
          emptyText={`Nothing studied in ${periodLabel(period)}.`}
        />
      </ChartCard>
    </>
  )
}

function SummarySkeleton() {
  return (
    <div className="space-y-4" aria-busy>
      <Skeleton className="block h-44 w-full rounded-2xl" />
      <div className="grid grid-cols-3 gap-2">
        {[0, 1, 2].map((i) => (
          <Skeleton key={i} className="block h-[4.75rem] w-full rounded-2xl" />
        ))}
      </div>
      <Skeleton className="block h-56 w-full rounded-2xl" />
    </div>
  )
}
