const GRAPH_BASE = 'https://graph.microsoft.com/v1.0'

export type GraphErrorKind =
  | 'auth' // token missing/expired; user must reconnect
  | 'forbidden' // permission denied
  | 'notFound'
  | 'network' // offline / request never reached Graph
  | 'throttled'
  | 'server'
  | 'conflict' // the file changed since it was read (If-Match failed)
  | 'locked' // the file is locked (e.g. open for editing elsewhere)
  | 'data' // the workbook contains data Daybook refuses to overwrite
  | 'unknown'

export class GraphError extends Error {
  readonly kind: GraphErrorKind
  readonly status: number
  readonly code: string

  constructor(kind: GraphErrorKind, message: string, status = 0, code = '') {
    super(message)
    this.name = 'GraphError'
    this.kind = kind
    this.status = status
    this.code = code
  }
}

type TokenProvider = () => Promise<string>

let getToken: TokenProvider = () => Promise.reject(new GraphError('auth', 'Not connected.'))
let fetcher: typeof fetch = (input, init) => fetch(input, init)

/** Wires the client to the auth layer (and, in tests / mock mode, to a fake fetch). */
export function configureGraph(options: { getToken: TokenProvider; fetcher?: typeof fetch }) {
  getToken = options.getToken
  if (options.fetcher) fetcher = options.fetcher
}

interface RequestOptions {
  body?: unknown
  /** Raw binary body (file upload). */
  binary?: BodyInit
  contentType?: string
  headers?: Record<string, string>
  /** Return the response body as bytes (file download) instead of parsing JSON. */
  bytes?: boolean
}

const RETRYABLE = new Set([429, 502, 503, 504])
const MAX_ATTEMPTS = 3
const TIMEOUT_MS = 20_000

export async function graph<T = unknown>(
  method: 'GET' | 'POST' | 'PATCH' | 'PUT' | 'DELETE',
  path: string,
  options: RequestOptions = {},
): Promise<T> {
  const token = await getToken()
  const headers: Record<string, string> = { Authorization: `Bearer ${token}`, ...options.headers }
  let body: BodyInit | undefined
  if (options.binary !== undefined) {
    body = options.binary
    headers['Content-Type'] = options.contentType ?? 'application/octet-stream'
  } else if (options.body !== undefined) {
    body = JSON.stringify(options.body)
    headers['Content-Type'] = 'application/json'
  }

  for (let attempt = 1; ; attempt++) {
    const res = await send(`${GRAPH_BASE}${path}`, { method, headers, body }, `${method} ${path}`)

    if (res.ok) {
      if (res.status === 204) return undefined as T
      if (options.bytes) return (await res.arrayBuffer()) as T
      const text = await res.text()
      return (text ? JSON.parse(text) : undefined) as T
    }

    if (RETRYABLE.has(res.status) && attempt < MAX_ATTEMPTS) {
      const retryAfter = Number(res.headers.get('Retry-After'))
      const waitMs = Number.isFinite(retryAfter) && retryAfter > 0 ? Math.min(retryAfter, 10) * 1000 : 600 * attempt
      await new Promise((r) => setTimeout(r, waitMs))
      continue
    }

    const error = await toGraphError(res, requestLabel(method, path))
    console.warn(`[graph] ${method} ${path} → ${res.status} ${error.code}`)
    throw error
  }
}

/** fetch with a timeout, turning transport failures into a user-facing GraphError. */
async function send(url: string, init: RequestInit, label: string): Promise<Response> {
  try {
    return await fetcher(url, { ...init, signal: AbortSignal.timeout(TIMEOUT_MS) })
  } catch (e) {
    console.warn(`[graph] ${label} failed`, e)
    // A timed-out upload may still have been applied; retries are safe because entries carry ids.
    if (e instanceof DOMException && e.name === 'TimeoutError') {
      throw new GraphError('network', 'Excel took too long to respond. Check your connection and try again.')
    }
    throw new GraphError('network', "Couldn't reach Excel. Check your connection and try again.")
  }
}

/** Downloads file bytes from a pre-authenticated OneDrive download URL (no Authorization header). */
export async function download(url: string): Promise<ArrayBuffer> {
  for (let attempt = 1; ; attempt++) {
    const res = await send(url, { method: 'GET' }, 'GET download')
    if (res.ok) return res.arrayBuffer()
    if (RETRYABLE.has(res.status) && attempt < MAX_ATTEMPTS) {
      await new Promise((r) => setTimeout(r, 600 * attempt))
      continue
    }
    throw await toGraphError(res, 'download link')
  }
}

/** Short name for a request, shown in otherwise unexplained errors: "GET item (drives)", "PUT content (me)". */
function requestLabel(method: string, path: string) {
  return `${method} ${path.endsWith('/content') ? 'content' : 'item'} (${path.startsWith('/me/') ? 'me' : 'drives'})`
}

async function toGraphError(res: Response, label: string): Promise<GraphError> {
  let code = ''
  let detail = ''
  try {
    const json = (await res.json()) as { error?: { code?: string; message?: string } }
    code = json.error?.code ?? ''
    detail = json.error?.message ?? ''
  } catch {
    /* non-JSON error body */
  }

  switch (res.status) {
    case 401:
      return new GraphError('auth', 'Microsoft access expired. Sign in again to continue.', 401, code)
    case 403:
      // Microsoft's code and words included: "accessDenied" from the wrong account reads differently
      // from a missing permission, and a screenshot then says which.
      return new GraphError(
        'forbidden',
        `Daybook doesn't have permission to use your OneDrive files (403${code ? ` ${code}` : ''}, ${label}${detail ? `: ${detail.slice(0, 160)}` : ''}).`,
        403,
        code,
      )
    case 409:
    case 412:
      return new GraphError('conflict', 'MyTracker.xlsx changed while saving.', res.status, code)
    case 423:
      return new GraphError(
        'locked',
        'MyTracker.xlsx is locked for editing somewhere else. Close it in Excel and try again.',
        423,
        code,
      )
    case 404:
      return new GraphError('notFound', "Couldn't find MyTracker.xlsx in your OneDrive.", 404, code)
    case 429:
      return new GraphError('throttled', 'Excel is busy right now. Wait a moment and try again.', 429, code)
    default:
      if (res.status >= 500) {
        return new GraphError('server', 'Excel is having trouble right now. Try again in a moment.', res.status, code)
      }
      if (detail) console.warn('[graph]', detail)
      // Status, code, request and Microsoft's own words, so a screenshot is enough to tell what went wrong.
      return new GraphError(
        'unknown',
        `Excel rejected the request (${res.status}${code ? ` ${code}` : ''}, ${label}${detail ? `: ${detail.slice(0, 160)}` : ''}).`,
        res.status,
        code,
      )
  }
}

export function isGraphError(e: unknown, kind?: GraphErrorKind): e is GraphError {
  return e instanceof GraphError && (kind === undefined || e.kind === kind)
}

/** A user-facing sentence for any error thrown by the service layer. Technical detail stays in the console. */
export function describeError(e: unknown): string {
  if (e instanceof GraphError) return e.message
  console.error(e)
  return 'Something unexpected went wrong.'
}
