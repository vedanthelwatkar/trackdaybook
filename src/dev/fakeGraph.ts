/**
 * In-memory fake of the Microsoft Graph DriveItem endpoints Daybook uses: item metadata,
 * pre-authenticated download, and content replace with If-Match. Used by unit tests and by
 * `npm run dev:mock` (never included in production builds).
 */

export interface FakeFile {
  name: string
  eTag: string
  /** The .xlsx bytes, base64 (so the mock can persist in localStorage). */
  base64: string
}

export interface FakeState {
  file: FakeFile | null
}

export interface FakeOptions {
  /** Simulated round-trip time in ms (mock mode uses this so saving states are visible). */
  latencyMs?: number
  /** Item IDs that resolve to the file (anything else is 404). */
  itemIds?: string[]
  /** Reject every /drives/{driveId}/... address with 400 invalidRequest (only /me/drive works). */
  rejectDrivePaths?: boolean
}

export interface FakeGraph {
  fetch: typeof fetch
  state: FakeState
  /** Make the next request never answer (a stalled connection). */
  hangNext(): void
  /** Make the next pre-authenticated download fail with this HTTP status. */
  failNextDownload(status: number, code?: string): void
  /** Make the next request fail with this HTTP status (or a network error when status is 0). */
  failNext(status: number, code?: string): void
  /** Apply the next upload, then fail as if the response was lost on the way back. */
  loseNextWriteResponse(): void
  /** Right before the next upload is checked, change the file (another device saving first). */
  changeBeforeNextWrite(change: (state: FakeState) => void): void
  /** Replace the file's content as if saved elsewhere; bumps the eTag. */
  replaceContent(base64: string): void
  calls: string[]
}

const DOWNLOAD_HOST = 'https://fake-download.daybook.test'

export const toBase64 = (bytes: ArrayBuffer | Uint8Array) => {
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes)
  let s = ''
  for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode(...u8.subarray(i, i + 0x8000))
  return btoa(s)
}
export const fromBase64 = (b64: string) => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))

const json = (status: number, body: unknown) =>
  new Response(body === undefined ? null : JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } })
const error = (status: number, code: string, message = code) => json(status, { error: { code, message } })

export function createFakeGraph(
  initial: FakeState = { file: null },
  onChange?: (s: FakeState) => void,
  options: FakeOptions = {},
): FakeGraph {
  const state = initial
  const calls: string[] = []
  const itemIds = new Set(options.itemIds ?? ['fake-item'])
  let version = 1
  let pendingFailure: { status: number; code: string } | null = null
  let downloadFailure: { status: number; code: string } | null = null
  let hang = false
  let loseWriteResponse = false
  let beforeWrite: ((s: FakeState) => void) | null = null

  const nextETag = () => `"{FAKE-${Date.now().toString(36)}-${version++}},1"`
  const meta = (id: string) => ({
    id,
    name: state.file!.name,
    eTag: state.file!.eTag,
    file: { mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
    '@microsoft.graph.downloadUrl': `${DOWNLOAD_HOST}/${encodeURIComponent(state.file!.eTag)}`,
  })

  const route = async (url: URL, init?: RequestInit): Promise<Response> => {
    const method = init?.method ?? 'GET'

    if (url.origin === DOWNLOAD_HOST) {
      calls.push('GET download')
      if (downloadFailure) {
        const { status, code } = downloadFailure
        downloadFailure = null
        return error(status, code)
      }
      if (!state.file) return error(404, 'itemNotFound')
      if (new Headers(init?.headers).has('Authorization')) return error(400, 'downloadUrlMustNotCarryAuth')
      return new Response(fromBase64(state.file.base64), { status: 200 })
    }

    const path = decodeURIComponent(url.pathname).replace('/v1.0', '')
    if (options.rejectDrivePaths && path.startsWith('/drives/')) {
      calls.push(`${method} drives path`)
      return error(400, 'invalidRequest', 'Invalid request')
    }
    // MyTracker.xlsx by name at the top of the OneDrive: found when the file exists, made when it doesn't.
    const byName = /^\/me\/drive\/root:\/([^/:]+)(:\/content)?$/.exec(path)
    if (byName) {
      const [, name, content] = byName
      const firstId = [...itemIds][0]!
      if (!content && method === 'GET') {
        calls.push('GET by name')
        return state.file && state.file.name === name ? json(200, meta(firstId)) : error(404, 'itemNotFound', 'The resource could not be found.')
      }
      if (content && method === 'PUT') {
        calls.push('PUT new file')
        if (state.file) return error(409, 'nameAlreadyExists', 'The specified item name already exists.')
        const body = init?.body
        const bytes = body instanceof ArrayBuffer || body instanceof Uint8Array ? body : null
        if (!bytes) return error(400, 'invalidBody')
        state.file = { name: name!, base64: toBase64(bytes), eTag: nextETag() }
        onChange?.(state)
        return json(201, meta(firstId))
      }
    }
    const m = /^\/(?:drives\/[^/]+|me\/drive)\/items\/([^/]+)(\/content)?$/.exec(path)
    if (!m) return error(400, 'unsupportedFakeRoute', `${method} ${path}`)
    const [, id, content] = m
    if (!state.file || !itemIds.has(id!)) return error(404, 'itemNotFound', 'The resource could not be found.')

    if (!content && method === 'GET') {
      calls.push('GET item')
      return json(200, meta(id!))
    }

    if (content && method === 'GET') {
      calls.push('GET content')
      return new Response(fromBase64(state.file.base64), { status: 200 })
    }

    if (content && method === 'PUT') {
      calls.push('PUT content')
      const hook = beforeWrite
      beforeWrite = null
      hook?.(state)
      const ifMatch = new Headers(init?.headers).get('If-Match')
      if (ifMatch !== state.file.eTag) return error(412, 'resourceModified', 'ETag does not match current item.')
      const body = init?.body
      const bytes = body instanceof ArrayBuffer ? body : body instanceof Uint8Array ? body : null
      if (!bytes) return error(400, 'invalidBody')
      state.file = { ...state.file, base64: toBase64(bytes), eTag: nextETag() }
      onChange?.(state)
      return json(200, meta(id!))
    }

    return error(405, 'methodNotAllowed', `${method} ${path}`)
  }

  const handler = async (input: RequestInfo | URL, init?: RequestInit): Promise<Response> => {
    if (hang) {
      hang = false
      return new Promise<Response>(() => {})
    }
    if (pendingFailure) {
      const { status, code } = pendingFailure
      pendingFailure = null
      if (status === 0) throw new TypeError('Failed to fetch')
      return error(status, code)
    }
    const response = await route(new URL(String(input)), init)
    if (options.latencyMs) await new Promise((r) => setTimeout(r, options.latencyMs))
    if (loseWriteResponse && init?.method === 'PUT' && response.ok) {
      loseWriteResponse = false
      throw new TypeError('Failed to fetch')
    }
    return response
  }

  return {
    fetch: handler as typeof fetch,
    state,
    calls,
    hangNext() {
      hang = true
    },
    failNextDownload(status, code = 'fakeFailure') {
      downloadFailure = { status, code }
    },
    failNext(status, code = 'fakeFailure') {
      pendingFailure = { status, code }
    },
    loseNextWriteResponse() {
      loseWriteResponse = true
    },
    changeBeforeNextWrite(change) {
      beforeWrite = change
    },
    replaceContent(base64) {
      if (!state.file) state.file = { name: 'MyTracker.xlsx', eTag: '', base64 }
      state.file = { ...state.file, base64, eTag: nextETag() }
      onChange?.(state)
    },
  }
}
