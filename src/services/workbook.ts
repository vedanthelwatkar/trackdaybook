/**
 * MyTracker.xlsx, edited entirely in the browser with SheetJS.
 *
 * Reads: fetch the file's eTag; reuse the cached bytes when it hasn't changed, otherwise download.
 * Writes (`transact`): download the latest version, apply the change to it, upload with
 * If-Match: <eTag>. If someone else saved in between (412), start over from their version.
 */
import type { WorkBook, WorkSheet } from 'xlsx'
import { currentVersion, downloadVersion, forgetFile, uploadIfUnchanged } from './driveFile'
import { clearCachedFile, loadCachedFile, saveCachedFile } from './fileCache'
import { GraphError, isGraphError } from './graphClient'
import type { Row, RowPatch, SheetData } from './sheets'
import { monthSheetRank } from '../lib/dates'

type XLSXModule = typeof import('xlsx')
let xlsxModule: Promise<XLSXModule> | null = null
// Loaded on demand so the app shell renders before the spreadsheet library arrives.
const loadXLSX = () => (xlsxModule ??= import('xlsx'))
const MAX_SAVE_BYTES = 5 * 1024 * 1024

export class Book {
  private readonly X: XLSXModule
  private readonly wb: WorkBook

  constructor(X: XLSXModule, wb: WorkBook) {
    this.X = X
    this.wb = wb
  }

  /**
   * The range that actually holds cells. Excel can declare a sheet's range all the way down to
   * row 1,048,576 (e.g. after formatting whole columns); walking that would visit millions of
   * empty cells and crash Safari on a phone, so the range is shrunk to the cells that exist.
   */
  private usedRange(ws: WorkSheet) {
    if (!ws['!ref']) return null
    const { utils } = this.X
    const declared = utils.decode_range(ws['!ref'])
    let maxR = -1
    let maxC = -1
    for (const key of Object.keys(ws)) {
      if (key.startsWith('!')) continue
      const { r, c } = utils.decode_cell(key)
      if (r > maxR) maxR = r
      if (c > maxC) maxC = c
    }
    if (maxR < declared.s.r) return null
    declared.e.r = Math.min(declared.e.r, maxR)
    declared.e.c = Math.min(declared.e.c, Math.max(maxC, declared.s.c))
    return declared
  }

  /** The workbook's sheet names, in tab order. */
  get sheetNames(): string[] {
    return [...this.wb.SheetNames]
  }

  /** The sheet's used range as rows, or null if there's no such sheet. */
  read(name: string): SheetData | null {
    const ws = this.wb.Sheets[name]
    if (!ws) return null
    const range = this.usedRange(ws)
    if (!range) return { rows: [], startRow: 1 }
    const rows: Row[] = []
    // Columns are read from A so row arrays line up with the fixed column layout.
    for (let r = range.s.r; r <= range.e.r; r++) {
      const row: Row = []
      for (let c = 0; c <= range.e.c; c++) {
        const cell = ws[this.X.utils.encode_cell({ r, c })] as { v?: unknown } | undefined
        const v = cell?.v
        row.push(typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean' ? v : '')
      }
      rows.push(row)
    }
    const blank = rows.every((row) => row.every((c) => c === ''))
    return blank ? { rows: [], startRow: 1 } : { rows, startRow: range.s.r + 1 }
  }

  /** Returns the sheet, creating it (with the header row) if it doesn't exist or is empty. */
  ensureSheet(name: string, headers: string[]): SheetData {
    if (!this.wb.Sheets[name]) this.X.utils.book_append_sheet(this.wb, this.X.utils.aoa_to_sheet([]), name)
    const data = this.read(name)!
    if (data.rows.length > 0) return data
    this.writeRow(name, 1, headers)
    return { rows: [headers], startRow: 1 }
  }

  /** Writes the non-null cells of one row; everything else in the workbook is left as it was. */
  writeRow(name: string, rowNumber: number, patch: RowPatch, existing: Row = []): Row {
    const ws = this.wb.Sheets[name] as WorkSheet
    const { utils } = this.X
    patch.forEach((v, c) => {
      if (v === null) return
      const addr = utils.encode_cell({ r: rowNumber - 1, c })
      ws[addr] = typeof v === 'number' ? { t: 'n', v } : typeof v === 'boolean' ? { t: 'b', v } : { t: 's', v }
    })
    // Also shrinks an oversized declared range, so Excel and later reads see the real extent.
    const range = this.usedRange(ws) ?? { s: { r: rowNumber - 1, c: 0 }, e: { r: rowNumber - 1, c: 0 } }
    range.s.r = Math.min(range.s.r, rowNumber - 1)
    range.e.r = Math.max(range.e.r, rowNumber - 1)
    range.s.c = Math.min(range.s.c, 0)
    range.e.c = Math.max(range.e.c, patch.length - 1)
    ws['!ref'] = utils.encode_range(range)
    return patch.map((v, i) => (v === null ? (existing[i] ?? '') : v))
  }

  /**
   * Inserts an empty column at `col` (0-based), moving every cell from there one column right,
   * column widths included. Returns false, changing nothing, on a sheet with formulas or merged
   * cells: their references would point at the wrong cells afterwards.
   */
  insertColumn(name: string, col: number): boolean {
    const ws = this.wb.Sheets[name]
    if (!ws) return false
    const { utils } = this.X
    if ((ws['!merges'] ?? []).length > 0) return false
    const cells = Object.keys(ws).filter((k) => !k.startsWith('!'))
    if (cells.some((k) => (ws[k] as { f?: string }).f)) return false
    const moving = cells
      .map((k) => ({ k, ...utils.decode_cell(k) }))
      .filter((x) => x.c >= col)
      .sort((a, b) => b.c - a.c) // rightmost first, so nothing is overwritten
    for (const x of moving) {
      ws[utils.encode_cell({ r: x.r, c: x.c + 1 })] = ws[x.k]
      delete ws[x.k]
    }
    const cols = ws['!cols']
    if (cols && cols.length > col) cols.splice(col, 0, {})
    if (ws['!ref']) {
      const range = utils.decode_range(ws['!ref'])
      if (range.e.c >= col) range.e.c += 1
      ws['!ref'] = utils.encode_range(range)
    }
    return true
  }

  /** Removes a whole row, moving the rows below it up by one (like Excel's Delete Row). */
  deleteRow(name: string, rowNumber: number) {
    const ws = this.wb.Sheets[name] as WorkSheet
    const { utils } = this.X
    const range = this.usedRange(ws)
    if (!range) return
    const target = rowNumber - 1
    if (target < range.s.r || target > range.e.r) return
    for (let r = target; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const below = ws[utils.encode_cell({ r: r + 1, c })] as unknown
        const addr = utils.encode_cell({ r, c })
        if (r < range.e.r && below !== undefined) ws[addr] = below
        else delete ws[addr]
      }
    }
    ws['!rows']?.splice(target, 1) // row heights move with their rows
    range.e.r = Math.max(range.s.r, range.e.r - 1)
    ws['!ref'] = utils.encode_range(range)
  }

  /**
   * Month sheets newest first ("Oct 2026 - Expenses", "Oct 2026 - Study", "Sep 2026 - …"), so the
   * current month is the first tab in Excel. Other sheets follow in their own order. Skipped when
   * the workbook has sheet-scoped defined names, which point at sheet positions.
   */
  /** The sheet order `orderMonthSheets` would produce, or null when nothing needs to move. */
  private monthSheetOrder() {
    const wb = this.wb
    if ((wb.Workbook?.Names ?? []).some((n) => n.Sheet !== undefined && n.Sheet !== null)) return null
    const sheets = wb.SheetNames.map((name, i) => ({ name, i, rank: monthSheetRank(name) }))
    const months = sheets.filter((x) => x.rank !== null).sort((a, b) => b.rank! - a.rank!)
    const next = [...months, ...sheets.filter((x) => x.rank === null)]
    return next.every((x, i) => x.i === i) ? null : next
  }

  /** True when the month sheets are out of order (e.g. a workbook from before this ordering). */
  get monthSheetsOutOfOrder(): boolean {
    return this.monthSheetOrder() !== null
  }

  private orderMonthSheets() {
    const wb = this.wb
    const next = this.monthSheetOrder()
    if (!next) return
    wb.SheetNames = next.map((x) => x.name)
    // Per-sheet properties (e.g. hidden) are stored by position: move them with their sheets.
    const props = wb.Workbook?.Sheets
    if (props) wb.Workbook!.Sheets = next.map((x) => props[x.i] ?? { name: x.name })
    // Open on the first tab, the newest month.
    const view = wb.Workbook?.Views?.[0]
    if (view) (view as { activeTab?: number }).activeTab = 0
  }

  toBytes(): ArrayBuffer {
    this.orderMonthSheets()
    // SheetJS also walks every sheet's declared range when saving; shrink them all first.
    for (const ws of Object.values(this.wb.Sheets)) {
      const used = this.usedRange(ws)
      if (used) ws['!ref'] = this.X.utils.encode_range(used)
    }
    // SheetJS keeps the theme it read as undecoded bytes and writes them back UTF-8 encoded again,
    // so every save doubled the non-ASCII font names in Excel's default theme (游ゴシック, 맑은 고딕):
    // the file reached 42 MB and crashed the tab. Save with SheetJS's own default theme instead.
    delete (this.wb as { Themes?: unknown }).Themes
    const bytes = this.X.write(this.wb, { type: 'array', bookType: 'xlsx', compression: true }) as ArrayBuffer
    // The data is a few KB a month; anything this big means something went wrong, so don't upload it.
    if (bytes.byteLength > MAX_SAVE_BYTES) {
      throw new GraphError('data', 'Saving would make MyTracker.xlsx unexpectedly large, so nothing was changed.')
    }
    return bytes
  }
}

/** Every .xlsx is a ZIP archive ("PK\x03\x04"). SheetJS would happily parse other files as CSV
 * and we'd then upload a converted workbook over them, so refuse anything else up front. */
const isZip = (bytes: ArrayBuffer) => {
  const b = new Uint8Array(bytes, 0, Math.min(4, bytes.byteLength))
  return b.length === 4 && b[0] === 0x50 && b[1] === 0x4b && b[2] === 0x03 && b[3] === 0x04
}

async function parse(bytes: ArrayBuffer): Promise<Book> {
  if (!isZip(bytes)) {
    throw new GraphError('data', "MyTracker.xlsx couldn't be opened as an Excel workbook. Nothing was changed.")
  }
  const X = await loadXLSX()
  try {
    // cellStyles keeps what SheetJS can round-trip (column widths, hidden rows); formulas are kept by default.
    return new Book(X, X.read(bytes, { type: 'array', cellStyles: true, cellNF: true }))
  } catch (e) {
    console.error('[workbook] parse failed', e)
    throw new GraphError('data', "MyTracker.xlsx couldn't be opened as an Excel workbook. Nothing was changed.")
  }
}

/** Whatever happens underneath (a stalled request, an unanswered token refresh), a fetch of the
 * file ends: after this long it fails with a retryable error, and a retry starts a fresh one. */
const FETCH_DEADLINE_MS = 25_000
function withDeadline<T>(task: () => Promise<T>): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = setTimeout(
      () => reject(new GraphError('network', 'Excel is taking too long to respond. Check your connection and try again.')),
      FETCH_DEADLINE_MS,
    )
    task().then(resolve, reject).finally(() => clearTimeout(timer))
  })
}

/** A new, empty MyTracker.xlsx for an account that has none. Its sheets are added as entries are saved. */
async function newWorkbook(): Promise<ArrayBuffer> {
  const X = await loadXLSX()
  const wb = X.utils.book_new()
  // A workbook needs a sheet; this one is Daybook's own (see subscriptions.ts), filled in on first use.
  X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet([]), 'Subscriptions')
  return X.write(wb, { type: 'array', bookType: 'xlsx', compression: true }) as ArrayBuffer
}

let cache: { eTag: string; bytes: ArrayBuffer } | null = null
const setCache = (next: { eTag: string; bytes: ArrayBuffer }) => {
  cache = next
  void saveCachedFile(next) // for the next launch; never waited on
}
let inflight: Promise<{ eTag: string; bytes: ArrayBuffer }> | null = null

/** The latest file bytes + eTag. One metadata call; the download is skipped when the eTag is unchanged. */
function latest(): Promise<{ eTag: string; bytes: ArrayBuffer }> {
  inflight ??= withDeadline(async () => {
    void loadXLSX() // fetch the spreadsheet library while the file downloads, not after
    // On a fresh launch, the copy kept on the device is read while OneDrive is asked for the version.
    const [version, kept] = await Promise.all([currentVersion(newWorkbook), cache ? null : loadCachedFile()])
    if (!cache && kept) cache = kept
    if (cache?.eTag === version.eTag) return cache
    const bytes = await downloadVersion(version)
    setCache({ eTag: version.eTag, bytes })
    return cache!
  }).finally(() => (inflight = null))
  return inflight
}

let parsed: { eTag: string; book: Promise<Book> } | null = null

/**
 * Read-only view of the latest workbook. Both tabs loading at once share one fetch, and one
 * parse per version: parsing is the slow part on a phone. Callers must not modify it
 * (`transact` parses its own copy to change).
 */
export async function readBook(): Promise<Book> {
  const { eTag, bytes } = await latest()
  if (parsed?.eTag !== eTag) {
    const book = parse(bytes)
    parsed = { eTag, book }
    book.catch(() => {
      if (parsed?.book === book) parsed = null
    })
  }
  return parsed.book
}

const MAX_ATTEMPTS = 3

/**
 * Applies `change` to the latest version of the workbook and uploads it, guarded by If-Match.
 * `change` must be a pure function of the book it's given: on a conflict it runs again on the
 * newer version. It returns `changed: false` when there's nothing to write (e.g. already saved).
 */
export async function transact<T>(change: (book: Book) => { result: T; changed: boolean }): Promise<T> {
  for (let attempt = 1; ; attempt++) {
    // The first attempt builds on the copy already in hand, skipping a round trip to ask
    // OneDrive for its version: the upload's If-Match still refuses it if the file changed,
    // and then the newer version is fetched and the change re-applied.
    const { eTag, bytes } = attempt === 1 && cache ? cache : await latest()
    const book = await parse(bytes)
    const { result, changed } = change(book)
    if (!changed) return result

    const next = book.toBytes()
    try {
      const newETag = await uploadIfUnchanged(next, eTag)
      setCache({ eTag: newETag, bytes: next })
      return result
    } catch (e) {
      if (!isGraphError(e, 'conflict')) throw e
      cache = null // someone else saved first: re-read their version and re-apply
      if (attempt >= MAX_ATTEMPTS) {
        throw new GraphError('conflict', 'MyTracker.xlsx kept changing while saving. Try again in a moment.', 412)
      }
    }
  }
}

/**
 * Puts existing month sheets newest first when they aren't (a one-off for older workbooks; every
 * save keeps the order after that). Checks the shared copy first, so it costs nothing when the
 * order is already right.
 */
export async function ensureMonthSheetOrder(): Promise<boolean> {
  if (!(await readBook()).monthSheetsOutOfOrder) return false
  return serialized(() => transact((book) => ({ result: true, changed: book.monthSheetsOutOfOrder })))
}

/** Runs write operations one at a time so two quick submissions can't race each other. */
let queue: Promise<unknown> = Promise.resolve()
export function serialized<T>(task: () => Promise<T>): Promise<T> {
  const run = queue.then(task, task)
  queue = run.catch(() => undefined)
  return run
}

/** Forget cached file state (sign-out, or tests simulating a fresh page load). */
export function forgetWorkbook() {
  cache = null
  parsed = null
  void clearCachedFile()
  forgetFile()
}

