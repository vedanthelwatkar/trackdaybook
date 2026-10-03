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
  type Period,
  type StudySummary,
  type Summary,
} from '../services/summary'
import { compactINR, compactMinutes } from '../lib/chartFormat'
import { BarList, ChartCard, ColumnChart, Delta, Donut, StatTile, type Segment } from './charts'
import { LoadError, Skeleton } from './ui'

/** Each category keeps one chart color everywhere (its slot in the fixed, validated order). */
const categoryColor = (category: string) => {
  const i = (CATEGORIES as readonly string[]).indexOf(category)
  return i === -1 ? 'var(--series-rest)' : `var(--series-${i + 1})`
}
/** A donut reads well up to six slices; the smallest of the rest fold into one. */
const MAX_SLICES = 6

function currentPeriod(kind: Period['kind'], now = new Date()): Period {
  return kind === 'month' ? { kind, year: now.getFullYear(), month: now.getMonth() } : { kind, year: now.getFullYear() }
}
const isAfterNow = (p: Period, now = new Date()) =>
  p.kind === 'year' ? p.year > now.getFullYear() : p.year * 12 + p.month > now.getFullYear() * 12 + now.getMonth()

const shortPeriod = (p: Period) => (p.kind === 'month' ? periodLabel(p).split(' ')[0]! : periodLabel(p))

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
      <header className="animate-rise">
        <p className="eyebrow">Summary</p>
        <div className="mt-3 flex flex-wrap items-center gap-2">
          <Segmented
            label="Period"
            value={period.kind}
            options={[
              ['month', 'Month'],
              ['year', 'Year'],
            ]}
            onChange={setKind}
          />
          <div className="flex items-center rounded-full border border-line bg-card/60">
            <button
              type="button"
              aria-label={`Previous ${period.kind}`}
              onClick={() => setPeriod(previousPeriod(period))}
              className="grid size-9 place-items-center rounded-full text-muted transition-colors hover:text-ink"
            >
              <CaretLeft size={14} weight="bold" aria-hidden />
            </button>
            <span className="min-w-[7.5rem] text-center text-sm font-medium text-ink" aria-live="polite">
              {periodLabel(period)}
            </span>
            <button
              type="button"
              aria-label={`Next ${period.kind}`}
              disabled={isAfterNow(next)}
              onClick={() => setPeriod(next)}
              className="grid size-9 place-items-center rounded-full text-muted transition-colors hover:text-ink disabled:opacity-30"
            >
              <CaretRight size={14} weight="bold" aria-hidden />
            </button>
          </div>
        </div>
        <div className="mt-2 flex flex-wrap items-center gap-2">
          <Segmented
            label="Show"
            value={view}
            options={[
              ['expenses', 'Expenses'],
              ['study', 'Study'],
            ]}
            onChange={setView}
          />
          {view === 'expenses' && (
            <label className="flex h-9 cursor-pointer items-center gap-2 rounded-full border border-line bg-card/60 px-3.5 text-sm text-ink-soft select-none">
              <input type="checkbox" checked={withSavings} onChange={(e) => setWithSavings(e.target.checked)} className="size-4 accent-[var(--color-ink)]" />
              Include savings
            </label>
          )}
        </div>
      </header>

      {error !== null && <LoadError message={describeError(error)} onRetry={() => setAttempt((n) => n + 1)} />}

      {!shown ? (
        error === null && <SummarySkeleton />
      ) : (
        <div className={`space-y-4 transition-opacity duration-200 ${stale ? 'opacity-50' : ''}`} aria-busy={stale}>
          {view === 'expenses' ? (
            <ExpensesSummary s={withSavings ? shown.expenses : shown.spending} withSavings={withSavings} period={shown.period} prevLabel={prevLabel} />
          ) : (
            <StudySummaryView s={shown.study} period={shown.period} prevLabel={prevLabel} />
          )}
        </div>
      )}
    </div>
  )
}

function Segmented<T extends string>({ label, value, options, onChange }: { label: string; value: T; options: [T, string][]; onChange: (v: T) => void }) {
  return (
    <div role="radiogroup" aria-label={label} className="flex rounded-full border border-line bg-card/60 p-0.5">
      {options.map(([v, text]) => (
        <button
          key={v}
          type="button"
          role="radio"
          aria-checked={value === v}
          onClick={() => onChange(v)}
          className={`h-8 rounded-full px-3.5 text-sm transition-colors duration-200 ${value === v ? 'bg-ink text-paper' : 'text-muted hover:text-ink'}`}
        >
          {text}
        </button>
      ))}
    </div>
  )
}

function Hero({ label, value, delta }: { label: string; value: string; delta: ReactNode }) {
  return (
    <div className="animate-rise pt-1">
      <p className="text-[3rem] leading-none font-semibold tracking-[-0.03em] text-ink">{value}</p>
      <p className="mt-2 text-sm text-muted">{label}</p>
      <p className="mt-1 text-xs text-muted">{delta}</p>
    </div>
  )
}

function ExpensesSummary({ s, withSavings, period, prevLabel }: { s: ExpenseSummary; withSavings: boolean; period: Period; prevLabel: string }) {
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
      <Hero label={`${what} in ${periodLabel(period)}`} value={formatINR(s.total)} delta={<Delta now={s.total} before={s.previousTotal} label={prevLabel} />} />

      <div className="grid grid-cols-2 gap-2.5">
        <StatTile label={withSavings ? 'Of which saved' : 'Saved (not counted)'} value={formatINR(s.saved)} />
        <StatTile label="Per day" value={formatINR(Math.round(s.perDay))} note="on average so far" />
        <StatTile label="Entries" value={String(s.entries)} note={`on ${s.activeDays} ${s.activeDays === 1 ? 'day' : 'days'}`} />
        <StatTile label="Biggest day" value={s.biggest ? formatINR(s.biggest.value) : '–'} note={s.biggest?.title} />
      </div>

      <ChartCard
        title={`${what} by ${by}`}
        subtitle={period.kind === 'month' ? 'Tap a bar for the day' : 'Tap a bar for the month'}
        table={{ columns: [by === 'day' ? 'Day' : 'Month', 'Amount'], rows: s.overTime.filter((b) => !b.future).map((b) => [b.title, formatINR(b.value)]) }}
      >
        <ColumnChart columns={s.overTime} format={formatINR} axisFormat={compactINR} ariaLabel={`${what} by ${by} in ${periodLabel(period)}`} />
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

function StudySummaryView({ s, period, prevLabel }: { s: StudySummary; period: Period; prevLabel: string }) {
  const by = period.kind === 'month' ? 'day' : 'month'
  const shownTopics = s.topics.slice(0, 8)
  const restTopics = s.topics.slice(8)
  return (
    <>
      <Hero
        label={`Studied in ${periodLabel(period)}`}
        value={formatDuration(s.minutes)}
        delta={<Delta now={s.minutes} before={s.previousMinutes} label={prevLabel} upIsGood />}
      />

      <div className="grid grid-cols-2 gap-2.5">
        <StatTile label="Days studied" value={String(s.activeDays)} />
        <StatTile label="Sessions" value={String(s.sessions)} />
        <StatTile label="Per study day" value={s.activeDays ? formatDuration(s.perActiveDay) : '–'} note="on average" />
        <StatTile label="Longest streak" value={`${s.longestStreak} ${s.longestStreak === 1 ? 'day' : 'days'}`} />
      </div>

      <ChartCard
        title={`Study time by ${by}`}
        subtitle={period.kind === 'month' ? 'Tap a bar for the day' : 'Tap a bar for the month'}
        table={{ columns: [by === 'day' ? 'Day' : 'Month', 'Time'], rows: s.overTime.filter((b) => !b.future).map((b) => [b.title, formatDuration(b.value)]) }}
      >
        <ColumnChart columns={s.overTime} format={formatDuration} axisFormat={compactMinutes} ariaLabel={`Study time by ${by} in ${periodLabel(period)}`} />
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
      <Skeleton className="block h-14 w-48" />
      <div className="grid grid-cols-2 gap-2.5">
        {[0, 1, 2, 3].map((i) => (
          <Skeleton key={i} className="block h-[4.75rem] w-full rounded-2xl" />
        ))}
      </div>
      <Skeleton className="block h-56 w-full rounded-2xl" />
    </div>
  )
}
