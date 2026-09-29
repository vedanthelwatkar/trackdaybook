import { GraphError } from './graphClient'
import type { Cell } from './sheets'

/** Reads a numeric cell. Blank → 0; text that isn't a number → null (so callers can refuse to overwrite it). */
export function readNumber(cell: Cell | null | undefined): number | null {
  if (cell === '' || cell === null || cell === undefined) return 0
  if (typeof cell === 'number') return Number.isFinite(cell) ? cell : null
  if (typeof cell === 'string') {
    const n = Number(cell.replace(/[,\s₹]/g, ''))
    return cell.trim() && Number.isFinite(n) ? n : null
  }
  return null
}

export type JsonArrayCell = { ok: true; items: unknown[] } | { ok: false }

/** Blank → empty list. Anything that isn't a JSON array → not ok (never overwritten). */
export function readJsonArray(cell: Cell | null | undefined): JsonArrayCell {
  if (cell === '' || cell === null || cell === undefined) return { ok: true, items: [] }
  if (typeof cell !== 'string') return { ok: false }
  try {
    const parsed: unknown = JSON.parse(cell)
    return Array.isArray(parsed) ? { ok: true, items: parsed } : { ok: false }
  } catch {
    return { ok: false }
  }
}

export const isRecord = (x: unknown): x is Record<string, unknown> => typeof x === 'object' && x !== null && !Array.isArray(x)

export const containsId = (items: unknown[], id: string) => items.some((x) => isRecord(x) && x.id === id)

export function invalidJsonError(column: string): GraphError {
  return new GraphError(
    'data',
    `Today's Excel data couldn't be read because the ${column} cell contains invalid JSON. Fix it in Excel, then try again.`,
  )
}

export function notANumberError(column: string): GraphError {
  return new GraphError('data', `Today's ${column} cell in Excel isn't a number. Fix it in Excel, then try again.`)
}
