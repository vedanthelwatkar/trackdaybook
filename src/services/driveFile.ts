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

const itemPath = (id: string) => {
  const { driveId } = fileTarget()
  return driveId
    ? `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(id)}`
    : `/me/drive/items/${encodeURIComponent(id)}`
}

// Personal OneDrive item IDs are usually "<driveId>!<suffix>". If only the suffix was configured,
// fall back to the full form once and remember whichever one works.
let resolvedId: string | null = null
const candidateIds = () => {
  if (resolvedId) return [resolvedId]
  const { driveId, itemId } = fileTarget()
  const ids = [itemId]
  if (driveId && !itemId.includes('!')) ids.push(`${driveId}!${itemId}`)
  return ids
}

async function getItem(): Promise<{ id: string; item: DriveItem }> {
  let lastError: unknown
  for (const id of candidateIds()) {
    try {
      const item = await graph<DriveItem>('GET', itemPath(id))
      resolvedId = id
      return { id, item }
    } catch (e) {
      if (!isGraphError(e, 'notFound')) throw e
      lastError = e
    }
  }
  console.warn('[drive] workbook item not found', lastError)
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
  const id = resolvedId ?? (await getItem()).id
  return graph<ArrayBuffer>('GET', `${itemPath(id)}/content`, { bytes: true })
}

/**
 * Replaces the file's content only if it is still at `eTag`. Throws a GraphError of kind
 * 'conflict' when the file changed in the meantime. Returns the new eTag.
 */
export async function uploadIfUnchanged(bytes: ArrayBuffer, eTag: string): Promise<string> {
  const id = resolvedId ?? (await getItem()).id
  const item = await graph<DriveItem>('PUT', `${itemPath(id)}/content`, {
    binary: bytes,
    contentType: XLSX_MIME,
    headers: { 'If-Match': eTag },
  })
  return item.eTag
}

export function forgetFile() {
  resolvedId = null
}
