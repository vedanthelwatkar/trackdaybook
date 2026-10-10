/**
 * The workbook as a OneDrive file (DriveItem): read metadata, download bytes, and replace the
 * content guarded by If-Match so a newer version is never overwritten by accident.
 * Works for personal OneDrive with the delegated Files.ReadWrite permission; no Excel API needed.
 */
import { fileTarget, WORKBOOK_LABEL } from './config'
import { download, graph, GraphError, isGraphError } from './graphClient'

export interface FileVersion {
  eTag: string
  name: string
  /** Missing when OneDrive doesn't hand one out; the content is then fetched through Graph. */
  downloadUrl?: string
}

interface DriveItem {
  id: string
  name: string
  eTag: string
  file?: { mimeType: string }
  '@microsoft.graph.downloadUrl'?: string
}

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

const drivePath = (id: string) => `/drives/${encodeURIComponent(fileTarget().driveId)}/items/${encodeURIComponent(id)}`
const mePath = (id: string) => `/me/drive/items/${encodeURIComponent(id)}`
/** MyTracker.xlsx at the top of the signed-in account's OneDrive, by name. */
const rootPath = `/me/drive/root:/${encodeURIComponent(WORKBOOK_LABEL)}`

// Ways to address the configured workbook (VITE_ONEDRIVE_*), tried in order. Personal OneDrive
// item IDs are usually "<driveId>!<suffix>", so a bare suffix is also tried in the full form
// (first: personal OneDrive 404s the bare suffix). OneDrive sometimes rejects the /drives/{driveId}
// address outright (400 invalidRequest) while the same item is fine through /me/drive.
const configuredPaths = () => {
  const { driveId, itemId } = fileTarget()
  if (!itemId) return []
  const ids = driveId && !itemId.includes('!') ? [`${driveId}!${itemId}`, itemId] : [itemId]
  return [...(driveId ? ids.map(drivePath) : []), ...ids.map(mePath)]
}

// The address that worked, remembered across launches so the next one goes straight to it.
const PATH_KEY = 'daybook:workbook-path'
let resolvedPath: string | null = null
let resolvedConfigured = false
function remember(path: string, configured: boolean) {
  resolvedPath = path
  resolvedConfigured = configured
  try {
    localStorage.setItem(PATH_KEY, JSON.stringify({ path, configured }))
  } catch {
    /* no storage: resolved again next launch */
  }
}
function remembered(): { path: string; configured: boolean } | null {
  if (resolvedPath) return { path: resolvedPath, configured: resolvedConfigured }
  try {
    const saved = JSON.parse(localStorage.getItem(PATH_KEY) ?? 'null') as { path?: unknown; configured?: unknown } | null
    return typeof saved?.path === 'string' ? { path: saved.path, configured: saved.configured === true } : null
  } catch {
    return null
  }
}

/** True when the workbook in use is the one configured in .env (its owner's), not one found or made by name. */
export const usingConfiguredFile = () => resolvedConfigured

// 403 too: the configured file belongs to one account; anyone else is refused it and gets their own.
const isWrongAddress = (e: unknown) => isGraphError(e, 'notFound') || isGraphError(e, 'forbidden') || (isGraphError(e) && e.status === 400)

/**
 * Finds the workbook: the address that worked last time, else the configured file, else
 * MyTracker.xlsx at the top of the signed-in account's OneDrive, which `create` makes when there
 * isn't one (a new account or a new phone just works).
 */
async function getItem(create?: () => Promise<ArrayBuffer>): Promise<{ path: string; item: DriveItem }> {
  const tried = new Set<string>()
  const refused: GraphError[] = []
  const attempt = async (path: string, configured: boolean) => {
    if (tried.has(path)) return null
    tried.add(path)
    try {
      const item = await graph<DriveItem>('GET', path)
      remember(configured ? path : mePath(item.id), configured)
      return { path: resolvedPath!, item }
    } catch (e) {
      if (!isWrongAddress(e)) throw e
      if (isGraphError(e, 'forbidden')) refused.push(e)
      return null
    }
  }

  const last = remembered()
  if (last) {
    const found = await attempt(last.path, last.configured)
    if (found) return found
    forgetFile()
  }
  for (const path of configuredPaths()) {
    const found = await attempt(path, true)
    if (found) return found
  }

  // By name, at the top of this account's OneDrive; made there when it isn't.
  try {
    const item = await graph<DriveItem>('GET', rootPath)
    remember(mePath(item.id), false)
    return { path: resolvedPath!, item }
  } catch (e) {
    if (!isGraphError(e, 'notFound')) {
      if (!isGraphError(e, 'forbidden')) throw e
      // Refused even its own OneDrive: the file permission is missing. Microsoft's reason included.
      const first = refused[0] ?? e
      throw new GraphError('forbidden', `${first.message} Disconnect, connect again and allow access to your files.`, 403, first.code)
    }
    if (!create) throw new GraphError('notFound', "Couldn't find MyTracker.xlsx in your OneDrive.", 404, e.code)
  }
  return createWorkbook(await create())
}

/** Makes MyTracker.xlsx at the top of the signed-in account's OneDrive. Never replaces one that's there. */
async function createWorkbook(bytes: ArrayBuffer): Promise<{ path: string; item: DriveItem }> {
  try {
    const item = await graph<DriveItem>('PUT', `${rootPath}:/content?@microsoft.graph.conflictBehavior=fail`, {
      binary: bytes,
      contentType: XLSX_MIME,
    })
    console.info('[drive] created MyTracker.xlsx')
    remember(mePath(item.id), false)
    return { path: resolvedPath!, item }
  } catch (e) {
    // Another device made it a moment ago: use that one.
    if (!isGraphError(e, 'conflict')) throw e
    const item = await graph<DriveItem>('GET', rootPath)
    remember(mePath(item.id), false)
    return { path: resolvedPath!, item }
  }
}

/** Current version of the file: its eTag and a short-lived pre-authenticated download URL. */
export async function currentVersion(create?: () => Promise<ArrayBuffer>): Promise<FileVersion> {
  const { item } = await getItem(create)
  if (!item.file || !/\.xlsx$/i.test(item.name)) {
    throw new GraphError('data', `The configured OneDrive item (“${item.name}”) isn't an .xlsx workbook.`)
  }
  return { eTag: item.eTag, name: item.name, downloadUrl: item['@microsoft.graph.downloadUrl'] || undefined }
}

/**
 * Downloads the file bytes. The pre-authenticated link is cheapest, but it expires and OneDrive
 * sometimes refuses it; then fetch the same content through Graph with the signed-in token.
 */
export async function downloadVersion(v: FileVersion): Promise<ArrayBuffer> {
  if (v.downloadUrl) {
    try {
      return await download(v.downloadUrl)
    } catch (e) {
      if (!isGraphError(e) || e.kind === 'network') throw e
      console.warn('[drive] download link refused, fetching through Graph', e)
    }
  }
  const path = resolvedPath ?? (await getItem()).path
  return graph<ArrayBuffer>('GET', `${path}/content`, { bytes: true })
}

/**
 * Replaces the file's content only if it is still at `eTag`. Throws a GraphError of kind
 * 'conflict' when the file changed in the meantime. Returns the new eTag.
 */
export async function uploadIfUnchanged(bytes: ArrayBuffer, eTag: string): Promise<string> {
  const path = resolvedPath ?? (await getItem()).path
  const item = await graph<DriveItem>('PUT', `${path}/content`, {
    binary: bytes,
    contentType: XLSX_MIME,
    headers: { 'If-Match': eTag },
  })
  return item.eTag
}

export function forgetFile() {
  resolvedPath = null
  resolvedConfigured = false
  try {
    localStorage.removeItem(PATH_KEY)
  } catch {
    /* ignore */
  }
}
