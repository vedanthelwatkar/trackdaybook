/**
 * Small hand-built SVG charts for the Summary tab (no chart library: the whole app stays light).
 * Conventions: thin marks with 4px rounded data-ends square at the baseline, hairline grid,
 * one hue per series, text in text colors only, a tooltip on every mark (pointer and keyboard),
 * and a table view on every chart card so no value depends on hovering.
 */
import { useEffect, useId, useRef, useState, type KeyboardEvent, type ReactNode } from 'react'
import { Table, ChartBar } from '@phosphor-icons/react'

/** A round axis maximum (1, 2, 2.5, 5 × 10ⁿ) at or above `max`, and the tick step. */
function niceScale(max: number, ticks = 3): { top: number; step: number } {
  if (max <= 0) return { top: 1, step: 1 }
  const raw = max / ticks
  const mag = 10 ** Math.floor(Math.log10(raw))
  const step = [1, 2, 2.5, 5, 10].map((f) => f * mag).find((s) => s >= raw)!
  return { top: step * Math.ceil(max / step), step }
}

/* ---------- card with table view ---------- */

export function ChartCard({
  title,
  subtitle,
  table,
  children,
}: {
  title: string
  subtitle?: ReactNode
  /** The same values as rows: the chart's accessible twin. Omit for charts whose values are all visible. */
  table?: { columns: [string, string]; rows: [string, string][] }
  children: ReactNode
}) {
  const [asTable, setAsTable] = useState(false)
  const headingId = useId()
  return (
    <section aria-labelledby={headingId} className="animate-rise rounded-2xl border border-line bg-card p-4 sm:p-5">
      <div className="mb-3 flex items-start justify-between gap-3">
        <div className="min-w-0">
          <h3 id={headingId} className="text-[15px] font-medium text-ink">
            {title}
          </h3>
          {subtitle && <p className="mt-0.5 text-xs text-muted">{subtitle}</p>}
        </div>
        {table && (
          <button
            type="button"
            aria-pressed={asTable}
            aria-label={asTable ? `Show ${title} as a chart` : `Show ${title} as a table`}
            onClick={() => setAsTable((v) => !v)}
            className="grid size-8 shrink-0 place-items-center rounded-full border border-line text-muted transition-colors hover:border-line-strong hover:text-ink"
          >
            {asTable ? <ChartBar size={15} aria-hidden /> : <Table size={15} aria-hidden />}
          </button>
        )}
      </div>
      {asTable && table ? <DataTable columns={table.columns} rows={table.rows} /> : children}
    </section>
  )
}

function DataTable({ columns, rows }: { columns: [string, string]; rows: [string, string][] }) {
  return (
    <div className="max-h-72 overflow-y-auto">
      <table className="w-full text-sm">
        <thead>
          <tr className="text-left text-xs text-muted">
            <th className="pb-2 font-normal">{columns[0]}</th>
            <th className="pb-2 text-right font-normal">{columns[1]}</th>
          </tr>
        </thead>
        <tbody>
          {rows.map(([a, b], i) => (
            <tr key={i} className="border-t border-line">
              <td className="py-2 text-ink-soft">{a}</td>
              <td className="py-2 text-right text-ink tabular">{b}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}

/* ---------- stat tile ---------- */

export function StatTile({ label, value, note }: { label: string; value: string; note?: ReactNode }) {
  return (
    <div className="rounded-2xl border border-line bg-card px-4 py-3.5">
      <p className="text-xs text-muted">{label}</p>
      <p className="mt-1 text-xl font-semibold tracking-[-0.01em] text-ink">{value}</p>
      {note && <p className="mt-0.5 text-xs text-muted">{note}</p>}
    </div>
  )
}

/** "▲ 12% vs September" in text colors; the arrow and words carry the direction, not color. */
export function Delta({ now, before, label, upIsGood = false }: { now: number; before: number | null; label: string; upIsGood?: boolean }) {
  if (before === null) return <span>No data for {label}</span>
  if (before === 0) return now === 0 ? <span>Same as {label}</span> : <span>Nothing in {label}</span>
  const pct = Math.round(((now - before) / before) * 100)
  if (pct === 0) return <span>Same as {label}</span>
  const up = pct > 0
  const good = up === upIsGood
  return (
    <span>
      <span className={good ? 'text-[var(--chart-good)]' : 'text-ink-soft'} aria-hidden>
        {up ? '▲' : '▼'}
      </span>{' '}
      {Math.abs(pct)}% {up ? 'more' : 'less'} than {label}
    </span>
  )
}

/* ---------- tooltip ---------- */

function Tooltip({ x, y, title, value, containerWidth }: { x: number; y: number; title: string; value: string; containerWidth: number }) {
  // Keep it inside the card: anchor left/right near the edges.
  const left = Math.min(Math.max(x, 70), containerWidth - 70)
  return (
    <div
      role="status"
      className="pointer-events-none absolute z-10 -translate-x-1/2 -translate-y-full rounded-lg border border-line bg-card px-2.5 py-1.5 text-center shadow-[0_8px_24px_-12px_rgba(28,27,24,0.35)]"
      style={{ left, top: y - 8 }}
    >
      <p className="text-sm font-semibold whitespace-nowrap text-ink tabular">{value}</p>
      <p className="text-[11px] whitespace-nowrap text-muted">{title}</p>
    </div>
  )
}

function useWidth<T extends HTMLElement>() {
  const ref = useRef<T>(null)
  const [width, setWidth] = useState(320)
  useEffect(() => {
    const el = ref.current
    if (!el) return
    const update = () => setWidth(el.clientWidth || 320)
    update()
    const ro = new ResizeObserver(update)
    ro.observe(el)
    return () => ro.disconnect()
  }, [])
  return [ref, width] as const
}

/* ---------- column chart (one series over time) ---------- */

export interface Column {
  label: string
  title: string
  value: number
  future?: boolean
}

export function ColumnChart({
  columns,
  format,
  axisFormat,
  height = 168,
  ariaLabel,
  average,
}: {
  columns: Column[]
  format: (n: number) => string
  axisFormat: (n: number) => string
  height?: number
  ariaLabel: string
  /** Draws a labelled hairline at this value (the period's average). */
  average?: number
}) {
  const [ref, width] = useWidth<HTMLDivElement>()
  const [active, setActive] = useState<number | null>(null)
  const axisW = 40
  const bottom = 22
  const top = 18
  const plotW = Math.max(60, width - axisW)
  const plotH = height - bottom - top
  const max = Math.max(0, ...columns.map((c) => c.value))
  const { top: yTop, step } = niceScale(max)
  const band = plotW / Math.max(1, columns.length)
  const barW = Math.max(3, Math.min(24, band - 2)) // 2px surface gap at least, never thicker than 24px
  const y = (v: number) => top + plotH - (v / yTop) * plotH
  const ticks = Array.from({ length: Math.round(yTop / step) + 1 }, (_, i) => i * step)
  // Label every bucket for 12 months (first letters when the bands are narrow); about every 5th day for a month.
  const every = columns.length > 12 ? 5 : 1
  const showLabel = (i: number) => columns.length <= 12 || i === 0 || (i + 1) % every === 0
  const short = columns.length <= 12 && band < 30
  const tickLabel = (c: Column) => (short ? c.label.slice(0, 1) : c.label)
  const peak = max > 0 ? columns.findIndex((c) => c.value === max) : -1

  const onKey = (e: KeyboardEvent) => {
    if (!['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(e.key)) return
    e.preventDefault()
    const last = columns.length - 1
    setActive((a) => {
      const cur = a ?? -1
      if (e.key === 'Home') return 0
      if (e.key === 'End') return last
      return Math.min(last, Math.max(0, cur + (e.key === 'ArrowRight' ? 1 : -1)))
    })
  }

  const a = active !== null ? columns[active] : null
  return (
    <div ref={ref} className="relative" onPointerLeave={() => setActive(null)}>
      <svg
        width={width}
        height={height}
        role="img"
        aria-label={`${ariaLabel}. Use the arrow keys to read each value, or switch to the table.`}
        tabIndex={0}
        onKeyDown={onKey}
        onBlur={() => setActive(null)}
        className="block touch-pan-y focus:outline-none focus-visible:rounded-md focus-visible:outline-2 focus-visible:outline-accent"
      >
        {ticks.map((t) => (
          <g key={t}>
            <line x1={axisW} x2={width} y1={y(t)} y2={y(t)} stroke={t === 0 ? 'var(--chart-axis)' : 'var(--chart-grid)'} strokeWidth={1} />
            <text x={axisW - 6} y={y(t)} dy="0.32em" textAnchor="end" className="fill-muted text-[10px] tabular">
              {axisFormat(t)}
            </text>
          </g>
        ))}
        {columns.map((c, i) => {
          const cx = axisW + band * i + band / 2
          const h = c.value > 0 ? Math.max(2, (c.value / yTop) * plotH) : 0
          const x = cx - barW / 2
          const r = Math.min(4, barW / 2, h)
          const base = top + plotH
          return (
            <g key={i}>
              {h > 0 && (
                <path
                  d={`M${x},${base} V${base - h + r} Q${x},${base - h} ${x + r},${base - h} H${x + barW - r} Q${x + barW},${base - h} ${x + barW},${base - h + r} V${base} Z`}
                  fill="var(--series-1)"
                  opacity={active === null || active === i ? 1 : 0.45}
                />
              )}
              {showLabel(i) && (
                <text x={cx} y={height - 6} textAnchor="middle" className={`text-[10px] ${c.future ? 'fill-faint' : 'fill-muted'}`}>
                  {tickLabel(c)}
                </text>
              )}
              {/* Hit target: the whole band, full height, bigger than the mark. */}
              <rect
                x={axisW + band * i}
                y={top}
                width={band}
                height={plotH}
                fill="transparent"
                onPointerEnter={() => setActive(i)}
                onPointerDown={() => setActive(i)}
              />
            </g>
          )
        })}
        {average !== undefined && average > 0 && max > 0 && (
          <g aria-hidden>
            <line x1={axisW} x2={width} y1={y(average)} y2={y(average)} stroke="var(--color-muted)" strokeWidth={1} opacity={0.7} />
            <text x={width - 2} y={y(average) - 4} textAnchor="end" className="fill-muted text-[10px] tabular">
              avg {axisFormat(average)}
            </text>
          </g>
        )}
        {peak >= 0 && active === null && (
          <text
            x={Math.min(Math.max(axisW + band * peak + band / 2, axisW + 20), width - 20)}
            y={y(max) - 6}
            textAnchor="middle"
            className="fill-ink-soft text-[10px] font-medium tabular"
          >
            {axisFormat(max)}
          </text>
        )}
      </svg>
      {max === 0 && (
        <p className="pointer-events-none absolute inset-x-0 text-center text-sm text-muted" style={{ top: top + plotH / 2 - 10, left: axisW }}>
          Nothing recorded
        </p>
      )}
      {a && active !== null && (
        <Tooltip
          x={axisW + band * active + band / 2}
          y={a.value > 0 ? y(a.value) : top + plotH}
          title={a.title}
          value={a.future ? 'Still to come' : format(a.value)}
          containerWidth={width}
        />
      )}
    </div>
  )
}

/* ---------- donut (part of a whole, few segments) ---------- */

export interface Segment {
  key: string
  label: string
  value: number
  color: string
}

export function Donut({ segments, centerTop, centerBottom, format, size = 176 }: {
  segments: Segment[]
  centerTop: string
  centerBottom: string
  format: (n: number) => string
  size?: number
}) {
  const [active, setActive] = useState<number | null>(null)
  const total = segments.reduce((s, x) => s + x.value, 0)
  const stroke = 22
  const r = size / 2 - stroke / 2 - 2
  const c = 2 * Math.PI * r
  // A 2px surface gap between segments (only when there is more than one).
  const gap = segments.length > 1 ? 2 : 0
  const lengths = segments.map((s) => (total ? (s.value / total) * c : 0))
  const offsets = lengths.map((_, i) => lengths.slice(0, i).reduce((a, b) => a + b, 0))
  const a = active !== null ? segments[active] : null
  return (
    <div className="relative mx-auto" style={{ width: size, height: size }} onPointerLeave={() => setActive(null)}>
      <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`} role="img" aria-label={segments.map((s) => `${s.label} ${format(s.value)}`).join(', ')}>
        <g transform={`rotate(-90 ${size / 2} ${size / 2})`}>
          {total === 0 && <circle cx={size / 2} cy={size / 2} r={r} fill="none" stroke="var(--chart-grid)" strokeWidth={stroke} />}
          {segments.map((s, i) => {
            const dash = Math.max(0, lengths[i]! - gap)
            return (
              <circle
                key={s.key}
                cx={size / 2}
                cy={size / 2}
                r={r}
                fill="none"
                stroke={s.color}
                strokeWidth={active === i ? stroke + 4 : stroke}
                strokeDasharray={`${dash} ${c - dash}`}
                strokeDashoffset={-offsets[i]!}
                opacity={active === null || active === i ? 1 : 0.5}
                className="cursor-default transition-[stroke-width,opacity] duration-150"
                onPointerEnter={() => setActive(i)}
                onPointerDown={() => setActive(i)}
              />
            )
          })}
        </g>
      </svg>
      <div className="pointer-events-none absolute inset-0 grid place-items-center text-center">
        <div>
          <p className="text-lg font-semibold tracking-[-0.01em] text-ink">{a ? format(a.value) : centerTop}</p>
          <p className="max-w-[7.5rem] truncate text-[11px] text-muted">{a ? `${a.label} · ${Math.round((a.value / total) * 100)}%` : centerBottom}</p>
        </div>
      </div>
    </div>
  )
}

/* ---------- horizontal bars with visible values (its own table) ---------- */

export interface BarRow {
  key: string
  label: string
  value: number
  /** Optional identity swatch (categories); bars are slot 1 otherwise. */
  color?: string
  note?: string
}

export function BarList({ rows, format, emptyText = 'Nothing here yet.' }: { rows: BarRow[]; format: (n: number) => string; emptyText?: string }) {
  const max = Math.max(0, ...rows.map((r) => r.value))
  if (max === 0) return <p className="py-4 text-center text-sm text-muted">{emptyText}</p>
  return (
    <ul className="space-y-3">
      {rows.map((r) => (
        <li key={r.key}>
          <div className="mb-1 flex items-baseline justify-between gap-3 text-sm">
            <span className="flex min-w-0 items-center gap-2 text-ink-soft">
              {r.color && <span className="size-2.5 shrink-0 rounded-[3px]" style={{ background: r.color }} aria-hidden />}
              <span className="truncate">{r.label}</span>
            </span>
            <span className="shrink-0 text-ink tabular">
              {format(r.value)}
              {r.note && <span className="ml-1.5 text-xs text-muted">{r.note}</span>}
            </span>
          </div>
          <div className="h-2 rounded-full bg-[var(--chart-grid)]" aria-hidden>
            <div
              className="h-2 rounded-full transition-[width] duration-500 ease-out-soft"
              style={{ width: `${Math.max(r.value > 0 ? 1.5 : 0, (r.value / max) * 100)}%`, background: r.color ?? 'var(--series-1)' }}
            />
          </div>
        </li>
      ))}
    </ul>
  )
}
