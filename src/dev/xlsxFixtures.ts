/** Build and read .xlsx bytes from plain arrays — for tests and mock mode only. */
import * as XLSX from 'xlsx'
import { fromBase64, toBase64 } from './fakeGraph'

export type Sheets = Record<string, (string | number | boolean)[][]>

export function sheetsToBase64(sheets: Sheets): string {
  const wb = XLSX.utils.book_new()
  const names = Object.keys(sheets)
  if (names.length === 0) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([]), 'Sheet1')
  for (const name of names) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sheets[name]!), name)
  return toBase64(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer)
}

export function base64ToSheets(base64: string): Sheets {
  const wb = XLSX.read(fromBase64(base64), { type: 'array' })
  const out: Sheets = {}
  for (const name of wb.SheetNames) {
    out[name] = XLSX.utils.sheet_to_json<(string | number | boolean)[]>(wb.Sheets[name]!, { header: 1, raw: true, defval: '' })
  }
  return out
}
