import { useEffect, useState } from 'react'
import { Check } from '@phosphor-icons/react'
import { fromDayKey } from '../lib/dates'
import { formatINR } from '../lib/money'
import { describeError, isGraphError } from '../services/graphClient'
import { loadOwed, setRepaid, stillOwed, type OwedSplit } from '../services/expenses'
import { ErrorNote, SectionTitle } from './ui'

const shortDate = (day: string) => fromDayKey(day).toLocaleDateString('en-IN', { day: 'numeric', month: 'short' })

/**
 * Split expenses someone hasn't paid back yet, from any day. Ticking a person marks their share
 * paid back, which takes it off your spending that day. `refreshKey` reloads the list (an expense
 * was added, edited or deleted); `onChanged` reloads the day's totals after a tick.
 */
export function OwedSection({ refreshKey, onChanged, onAuthLost }: { refreshKey: unknown; onChanged: () => void; onAuthLost: () => void }) {
  const [list, setList] = useState<OwedSplit[]>([])
  // Ticked here this session: kept on screen once fully paid back, so a mistaken last tick can be undone.
  const [touched, setTouched] = useState<Map<string, OwedSplit>>(new Map())
  const [saving, setSaving] = useState<Set<string>>(new Set())
  const [error, setError] = useState<string | null>(null)

  useEffect(() => {
    let cancelled = false
    loadOwed().then(
      (l) => {
        if (cancelled) return
        setList(l)
        // Fresh from Excel now; keep only the fully paid back ones, which the list no longer has.
        setTouched((t) => new Map([...t].filter(([id]) => !l.some((o) => o.id === id))))
      },
      (e: unknown) => {
        if (cancelled) return
        if (isGraphError(e, 'auth')) onAuthLost()
        setError(describeError(e))
      },
    )
    return () => {
      cancelled = true
    }
  }, [refreshKey, onAuthLost])

  const items = [...list.map((o) => touched.get(o.id) ?? o), ...[...touched.values()].filter((t) => !list.some((o) => o.id === t.id))].sort(
    (a, b) => fromDayKey(b.day).getTime() - fromDayKey(a.day).getTime(),
  )
  if (items.length === 0 && !error) return null
  const total = items.reduce((a, o) => a + stillOwed(o.split), 0)

  async function toggle(o: OwedSplit, name: string, repaid: boolean) {
    const key = `${o.id}:${name}`
    setSaving((s) => new Set(s).add(key))
    setError(null)
    try {
      const updated = await setRepaid({ id: o.id, day: o.day, name, repaid })
      setTouched((t) => new Map(t).set(o.id, updated))
      onChanged()
    } catch (e) {
      if (isGraphError(e, 'auth')) onAuthLost()
      setError(`Couldn't save that. ${describeError(e)}`)
    } finally {
      setSaving((s) => {
        const next = new Set(s)
        next.delete(key)
        return next
      })
    }
  }

  return (
    <section aria-labelledby="owed-title" className="animate-rise [animation-delay:135ms]">
      <SectionTitle aside={total > 0 ? `${formatINR(total)} to get back` : 'All paid back'}>
        <span id="owed-title">Owed to you</span>
      </SectionTitle>
      {error && <ErrorNote message={error} />}
      <ul>
        {items.map((o) => {
          const mine = Math.max(0, o.fullAmount - o.split.reduce((a, p) => a + p.share, 0))
          return (
            <li key={o.id} className="border-b border-line py-3.5 last:border-b-0">
              <div className="flex items-baseline justify-between gap-3">
                <p className="min-w-0 truncate text-[15px] text-ink">{o.item}</p>
                <p className="shrink-0 text-[13px] text-muted">
                  {shortDate(o.day)} · you paid <span className="tabular">{formatINR(o.fullAmount)}</span>
                </p>
              </div>
              <div className="mt-2.5 flex flex-wrap gap-1.5">
                <span className="flex h-8 items-center gap-1.5 rounded-full bg-paper px-3 text-[13px] text-muted">
                  <Check size={12} weight="bold" aria-hidden />
                  You <span className="tabular">{formatINR(mine)}</span>
                </span>
                {o.split.map((p) => {
                  const busy = saving.has(`${o.id}:${p.name}`)
                  return (
                    <button
                      key={p.name}
                      type="button"
                      role="checkbox"
                      aria-checked={p.repaid}
                      aria-busy={busy}
                      aria-label={`${p.name} paid back ${formatINR(p.share)} for ${o.item}${p.repaid && p.repaidOn ? ` on ${shortDate(p.repaidOn)}` : ''}`}
                      disabled={busy}
                      onClick={() => toggle(o, p.name, !p.repaid)}
                      className="group flex h-8 items-center gap-1.5 rounded-full border border-line px-3 text-[13px] text-ink transition-[background-color,border-color,color,opacity,transform] duration-200 hover:border-line-strong active:scale-95 disabled:opacity-50 aria-checked:border-ink aria-checked:bg-ink aria-checked:text-paper"
                    >
                      <span className="grid size-4 place-items-center rounded-full border border-line-strong group-aria-checked:border-paper" aria-hidden>
                        {p.repaid && <Check size={10} weight="bold" />}
                      </span>
                      {p.name}
                      <span className="tabular">{formatINR(p.share)}</span>
                      {p.repaid && p.repaidOn && <span className="opacity-70">· {shortDate(p.repaidOn)}</span>}
                    </button>
                  )
                })}
              </div>
            </li>
          )
        })}
      </ul>
      <p className="mt-2 text-xs text-muted">Tick someone when they pay you back. Their share comes off your spending that day.</p>
    </section>
  )
}
