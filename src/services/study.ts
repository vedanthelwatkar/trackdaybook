import { dayKey, normaliseDateCell, sheetName, timeOfDay } from '../lib/dates'
import { containsId, invalidJsonError, isRecord, notANumberError, readJsonArray, readNumber } from './cells'
import { findRow, nextRowNumber, withRow, type Row, type RowPatch, type SheetData } from './sheets'
import { readBook, serialized, transact } from './workbook'

export const STUDY_HEADERS = ['Date', 'Total Duration', 'Topics']

export interface StudySession {
  /** Client-generated; makes retries after a network failure idempotent. */
  id?: string
  topic: string
  /** Minutes. */
  duration: number
  time: string
}

export interface StudySnapshot {
  day: string
  todayMinutes: number
  monthMinutes: number
  sessions: StudySession[]
  /** Today's Topics cell isn't valid JSON. */
  topicsInvalid: boolean
}

export interface NewSession {
  id: string
  topic: string
  duration: number
  /** When it was studied; defaults to now. May be an earlier day, even in another month. */
  at?: Date
}

function toSessions(items: unknown[]): StudySession[] {
  return items.filter(isRecord).map((x) => ({
    id: typeof x.id === 'string' ? x.id : undefined,
    topic: typeof x.topic === 'string' ? x.topic : '',
    duration: typeof x.duration === 'number' ? x.duration : (readNumber(x.duration as string) ?? 0),
    time: typeof x.time === 'string' ? x.time : '',
  }))
}

/** Cells to write for adding `session` to the day's row (null = leave untouched), based on the row as it is in Excel now. */
export function mergeSession(existing: Row | null, day: string, session: StudySession): RowPatch {
  const total = readNumber(existing?.[1])
  if (total === null) throw notANumberError('Total Duration')
  const topics = readJsonArray(existing?.[2])
  if (!topics.ok) throw invalidJsonError('Topics')

  return [existing ? null : day, total + session.duration, JSON.stringify([...topics.items, session])]
}

function snapshot(data: SheetData | null, day: string): StudySnapshot {
  const today = data ? findRow(data, (c) => normaliseDateCell(c) === day)?.row : undefined
  const topics = readJsonArray(today?.[2])
  let monthMinutes = 0
  for (const row of data?.rows ?? []) {
    if (normaliseDateCell(row[0])) monthMinutes += readNumber(row[1]) ?? 0 // skips header and stray rows
  }
  return {
    day,
    todayMinutes: today ? (readNumber(today[1]) ?? 0) : 0,
    monthMinutes,
    sessions: topics.ok ? toSessions(topics.items) : [],
    topicsInvalid: !topics.ok,
  }
}

export async function loadStudy(now = new Date()): Promise<StudySnapshot> {
  return snapshot((await readBook()).read(sheetName('Study', now)), dayKey(now))
}

export function addSession(input: NewSession, now = new Date()): Promise<StudySnapshot> {
  const name = sheetName('Study', now)
  const day = dayKey(now)
  const at = input.at ?? now
  const atName = sheetName('Study', at)
  const atDay = dayKey(at)
  const session: StudySession = { id: input.id, topic: input.topic.trim(), duration: input.duration, time: timeOfDay(at) }

  return serialized(() =>
    transact((book) => {
      const data = book.ensureSheet(atName, STUDY_HEADERS)
      const found = findRow(data, (c) => normaliseDateCell(c) === atDay)
      // The screen always shows today, whichever day the session went to.
      const todayData = (written: SheetData) => (atDay === day ? written : book.read(name))

      const existing = readJsonArray(found?.row[2])
      if (existing.ok && containsId(existing.items, input.id)) return { result: snapshot(todayData(data), day), changed: false }

      const patch = mergeSession(found?.row ?? null, atDay, session)
      const rowNumber = found?.rowNumber ?? nextRowNumber(data)
      const written = book.writeRow(atName, rowNumber, patch, found?.row)
      return { result: snapshot(todayData(withRow(data, rowNumber, written)), day), changed: true }
    }),
  )
}

/** Removes one of the day's sessions by id and takes its minutes off Total Duration. */
export function removeSession(existing: Row, id: string): RowPatch | 'delete-row' | null {
  const topics = readJsonArray(existing[2])
  if (!topics.ok) throw invalidJsonError('Topics')
  const index = topics.items.findIndex((x) => isRecord(x) && x.id === id)
  if (index === -1) return null
  const total = readNumber(existing[1])
  if (total === null) throw notANumberError('Total Duration')
  const session = topics.items[index] as Record<string, unknown>
  const minutes = typeof session.duration === 'number' ? session.duration : (readNumber(session.duration as string) ?? 0)
  const rest = topics.items.filter((_, i) => i !== index)
  const left = Math.max(0, total - minutes)
  if (rest.length === 0 && left === 0) return 'delete-row' // nothing left that day
  return [null, left, JSON.stringify(rest)]
}

export function deleteSession(id: string, now = new Date()): Promise<StudySnapshot> {
  const name = sheetName('Study', now)
  const day = dayKey(now)
  return serialized(() =>
    transact((book) => {
      const data = book.read(name)
      const found = data && findRow(data, (c) => normaliseDateCell(c) === day)
      const patch = found ? removeSession(found.row, id) : null
      if (!data || !found || !patch) return { result: snapshot(data, day), changed: false }
      if (patch === 'delete-row') {
        book.deleteRow(name, found.rowNumber)
        return { result: snapshot(book.read(name), day), changed: true }
      }
      const written = book.writeRow(name, found.rowNumber, patch, found.row)
      return { result: snapshot(withRow(data, found.rowNumber, written), day), changed: true }
    }),
  )
}
