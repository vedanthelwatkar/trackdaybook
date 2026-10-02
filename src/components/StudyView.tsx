import { useCallback, useEffect, useRef, type FormEvent } from 'react'
import { BookOpenText } from '@phosphor-icons/react'
import { useDayData } from '../hooks/useDayData'
import { focusAfterSave, hasFinePointer } from '../lib/pointer'
import { useDelete } from '../hooks/useDelete'
import { useDraft } from '../hooks/useDraft'
import { useNow } from '../hooks/useNow'
import { useViewedDay } from '../hooks/useViewedDay'
import { useSubmit } from '../hooks/useSubmit'
import { newestFirst, resolveWhen } from '../lib/dates'
import { formatDuration, parseDuration } from '../lib/duration'
import { describeError } from '../services/graphClient'
import { addSession, deleteSession, loadStudy } from '../services/study'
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
  topic: string
  duration: string
  /** datetime-local value, or '' for "now". */
  when: string
  /** Idempotency id of the session being saved (see ExpensesView). */
  id?: string
}
const EMPTY: Draft = { topic: '', duration: '', when: '' }
const PRESETS = ['15m', '30m', '45m', '1h', '1.5h', '2h']

export function StudyView({ focusToken, day, onAuthLost }: Props) {
  const [draft, setDraft] = useDraft<Draft>('study', EMPTY)
  const now = useNow()
  const when = resolveWhen(draft.when, now)
  // Everything below the form shows the picked day, so it always matches where a session goes.
  const view = useViewedDay(when.future ? null : when.picked, day, now)
  const load = useCallback(() => loadStudy(view.date), [view.date])
  const { data, setData, error: loadError, loading, retry } = useDayData(load, view.day, onAuthLost)
  const status: FigureStatus = data ? 'ready' : loading ? 'loading' : 'unavailable'
  const submit = useSubmit('session', onAuthLost)
  const remove = useDelete('session', (id: string) => deleteSession(id, view.date), setData, onAuthLost)
  const topicRef = useRef<HTMLInputElement>(null)
  const durationRef = useRef<HTMLInputElement>(null)

  const minutes = parseDuration(draft.duration)
  const durationInvalid = draft.duration.trim() !== '' && minutes === null
  const topic = draft.topic.trim()
  const canSubmit = topic !== '' && minutes !== null && !when.future

  useEffect(() => {
    // Wait a frame: the panel was hidden until this render.
    if (focusToken && hasFinePointer()) requestAnimationFrame(() => topicRef.current?.focus({ preventScroll: true }))
  }, [focusToken])

  const update = (patch: Partial<Draft>) => {
    setDraft((d) => ({ ...d, ...patch, id: undefined }))
    submit.clearError()
  }

  async function onSubmit(e: FormEvent) {
    e.preventDefault()
    if (!topic) return topicRef.current?.focus()
    if (minutes === null) return durationRef.current?.focus()
    if (when.future) return
    const id = draft.id ?? crypto.randomUUID()
    setDraft((d) => ({ ...d, id }))
    const saved = await submit.run(async () => {
      setData(await addSession({ id, topic, duration: minutes, at: when.picked ?? undefined }))
    })
    if (saved) {
      setDraft({ ...EMPTY, when: draft.when }) // keep the picked date for filling in a past day
      focusAfterSave(topicRef.current)
    }
  }

  const sessions = data ? newestFirst(data.sessions) : []

  return (
    <div className="space-y-6">
      <TodayHeading date={view.longLabel} word={view.word}>
        <MonthTotal status={status} testId="study-month-total" label={view.monthLabel}>
          <AnimatedNumber value={data?.monthMinutes ?? 0} format={formatDuration} />
        </MonthTotal>
        {loadError !== null && !loading && <LoadError message={describeError(loadError)} onRetry={retry} />}
        {data?.topicsInvalid && (
          <ErrorNote message={`${view.possessive} Excel data couldn't be read because the Topics cell contains invalid JSON. Fix that cell in Excel. Daybook won't overwrite it.`} />
        )}
      </TodayHeading>

      <Card className="animate-rise [animation-delay:60ms]">
        <form onSubmit={onSubmit} noValidate aria-label="Add study session" className="space-y-4">
          <div>
            <FieldLabel
              htmlFor="topic"
              hint={<WhenPill value={draft.when} at={when.at} now={now} future={when.future} onChange={(v) => update({ when: v })} />}
            >
              Topic
            </FieldLabel>
            <input
              ref={topicRef}
              id="topic"
              name="topic"
              autoComplete="off"
              autoCapitalize="words"
              enterKeyHint="next"
              maxLength={80}
              placeholder="What did you study?"
              value={draft.topic}
              onChange={(e) => update({ topic: e.target.value })}
              onKeyDown={(e) => {
                if (e.key === 'Enter' && minutes === null) {
                  e.preventDefault()
                  durationRef.current?.focus()
                }
              }}
              className={textInputClass}
            />
          </div>

          <div>
            <FieldLabel
              htmlFor="duration"
              hint={
                durationInvalid ? (
                  <span id="duration-hint" className="text-xs text-danger">
                    Try “1h 30m” or “90m”
                  </span>
                ) : (
                  minutes !== null && (
                    <span id="duration-hint" className="font-mono text-xs text-muted tabular">
                      = {minutes} min
                    </span>
                  )
                )
              }
            >
              Duration
            </FieldLabel>
            <input
              ref={durationRef}
              id="duration"
              name="duration"
              autoComplete="off"
              autoCapitalize="none"
              spellCheck={false}
              enterKeyHint="done"
              placeholder="1h 30m"
              value={draft.duration}
              onChange={(e) => update({ duration: e.target.value })}
              aria-invalid={durationInvalid}
              aria-describedby={draft.duration ? 'duration-hint' : undefined}
              className={`${textInputClass} font-mono ${durationInvalid ? 'border-danger focus:border-danger' : ''}`}
            />
            <div className="mt-2.5 grid grid-cols-3 gap-1.5 min-[380px]:grid-cols-6" role="group" aria-label="Quick durations">
              {PRESETS.map((p) => {
                const selected = parseDuration(p) === minutes
                return (
                  <button
                    key={p}
                    type="button"
                    aria-pressed={selected}
                    onClick={() => update({ duration: selected ? '' : p })}
                    className="h-9 rounded-md border border-line px-1 font-mono text-xs whitespace-nowrap text-ink-soft transition-[background-color,border-color,color,transform] duration-200 hover:border-line-strong active:scale-95 aria-pressed:border-ink aria-pressed:bg-ink aria-pressed:text-paper"
                  >
                    {p}
                  </button>
                )
              })}
            </div>
          </div>

          <div>
            <SubmitButton state={submit.state} label="Add session" disabled={!canSubmit} />
            {submit.error && <ErrorNote message={submit.error} />}
          </div>
        </form>
      </Card>

      <section aria-label="Total" className="animate-rise pt-2 [animation-delay:90ms]">
        <BigFigure label={`studied ${view.when}`} status={status}>
          <AnimatedNumber value={data?.todayMinutes ?? 0} format={formatDuration} />
        </BigFigure>
      </section>

      <section aria-labelledby="study-sessions" className="animate-rise [animation-delay:120ms]">
        <SectionTitle
          aside={sessions.length > 0 ? `${sessions.length} ${sessions.length === 1 ? 'session' : 'sessions'}` : undefined}
        >
          <span id="study-sessions">{view.possessive} sessions</span>
        </SectionTitle>
        {remove.error && <ErrorNote message={remove.error} />}
        {sessions.length === 0 ? (
          status !== 'ready' ? (
            loading && <SkeletonRows />
          ) : (
            <EmptyState
              icon={<BookOpenText size={20} aria-hidden />}
              title={view.isToday ? 'Nothing studied yet today.' : `Nothing studied ${view.when}.`}
              body={view.isToday ? 'Log a session when you finish one. Even twenty minutes counts.' : 'Anything you add above now goes to this day.'}
            />
          )
        ) : (
          <ul>
            {sessions.map((s, i) => (
              <li
                key={s.id ?? `${s.time}-${i}`}
                className="animate-rise flex items-center justify-between gap-4 border-b border-line py-3.5 last:border-b-0"
              >
                <div className="min-w-0">
                  <p className="truncate text-[15px] text-ink">{s.topic}</p>
                  <p className="mt-0.5 font-mono text-xs text-muted tabular">{s.time}</p>
                </div>
                <div className="flex shrink-0 items-center gap-2">
                  <p className="font-serif text-[22px] tracking-[-0.01em] tabular">{formatDuration(Number(s.duration) || 0)}</p>
                  {s.id && <DeleteButton label={`${s.topic} ${formatDuration(Number(s.duration) || 0)}`} onDelete={() => remove.run(s.id!)} />}
                </div>
              </li>
            ))}
          </ul>
        )}
      </section>
    </div>
  )
}
