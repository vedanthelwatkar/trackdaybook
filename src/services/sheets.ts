/** Plain row/sheet shapes shared by the workbook layer and the expense/study logic. */
export type Cell = string | number | boolean
export type Row = Cell[]
/** Values to write; `null` leaves that cell exactly as it is (value, formula and formatting). */
export type RowPatch = (Cell | null)[]

export interface SheetData {
  /** Rows of the sheet's used range, starting at `startRow` (1-based Excel row number). */
  rows: Row[]
  startRow: number
}

/** Finds the row whose first cell matches; returns its Excel row number and values. */
export function findRow(data: SheetData, matches: (firstCell: Cell | undefined) => boolean) {
  for (let i = 0; i < data.rows.length; i++) {
    const row = data.rows[i]!
    if (matches(row[0])) return { rowNumber: data.startRow + i, row }
  }
  return null
}

export const nextRowNumber = (data: SheetData) => data.startRow + data.rows.length

/** The sheet data with one row replaced/appended. */
export function withRow(data: SheetData, rowNumber: number, row: Row): SheetData {
  const rows = [...data.rows]
  rows[rowNumber - data.startRow] = row
  return { ...data, rows }
}
