/**
 * The workbook as a OneDrive file (DriveItem): read metadata, download bytes, and replace the
 * content guarded by If-Match so a newer version is never overwritten by accident.
 * Works for personal OneDrive with the delegated Files.ReadWrite permission; no Excel API needed.
 */
import { fileTarget } from './config'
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

// Ways to address the workbook, tried in order until one works; the winner is remembered.
// Personal OneDrive item IDs are usually "<driveId>!<suffix>", so a bare suffix is also tried in
// the full form (first). OneDrive sometimes rejects the /drives/{driveId} address outright (400
// invalidRequest) while the same item is fine through /me/drive, so that's tried as well.
let resolvedPath: string | null = null
const candidatePaths = () => {
  if (resolvedPath) return [resolvedPath]
  const { driveId, itemId } = fileTarget()
  // The full form goes first: personal OneDrive 404s the bare suffix, which only adds a request.
  const ids = driveId && !itemId.includes('!') ? [`${driveId}!${itemId}`, itemId] : [itemId]
  return [...(driveId ? ids.map(drivePath) : []), ...ids.map(mePath)]
}

// 403 too: one address can be refused while another reaches the same file.
const isWrongAddress = (e: unknown) => isGraphError(e, 'notFound') || isGraphError(e, 'forbidden') || (isGraphError(e) && e.status === 400)

async function getItem(): Promise<{ path: string; item: DriveItem }> {
  let lastError: unknown
  let forbidden: GraphError | null = null
  for (const path of candidatePaths()) {
    try {
      const item = await graph<DriveItem>('GET', path)
      resolvedPath = path
      return { path, item }
    } catch (e) {
      if (!isWrongAddress(e)) throw e
      if (isGraphError(e, 'forbidden')) forbidden ??= e
      lastError = e
    }
  }
  console.warn('[drive] workbook item not found', lastError)
  // Refused rather than missing: usually signed in with a Microsoft account that doesn't own the file.
  if (forbidden) {
    throw new GraphError(
      'forbidden',
      `${forbidden.message} Check you're connected with the Microsoft account that owns MyTracker.xlsx.`,
      403,
      forbidden.code,
    )
  }
  // Every address was rejected as malformed rather than missing: say so, with the code.
  if (isGraphError(lastError) && lastError.status === 400) throw lastError
  throw new GraphError(
    'notFound',
    "Couldn't find MyTracker.xlsx in your OneDrive. Check the file still exists and that VITE_ONEDRIVE_ITEM_ID points to it.",
    404,
  )
}

/** Current version of the file: its eTag and a short-lived pre-authenticated download URL. */
export async function currentVersion(): Promise<FileVersion> {
  const { item } = await getItem()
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
}
