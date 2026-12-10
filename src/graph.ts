// Cliente mínimo do Microsoft Graph para o Planner (leitura e PATCH com ETag).
// Segue @odata.nextLink, respeita Retry-After (429/503) e renova o token uma vez num 401.
import { MESSAGES, PlannerError, type Auth } from './auth'

export const GRAPH = 'https://graph.microsoft.com/v1.0'
const GRAPH_ORIGIN = new URL(GRAPH).origin
const MAX_PAGES = 20

function resolveGraphUrl(url: string): string {
  let resolved: URL
  try {
    resolved = url.startsWith('/') ? new URL(GRAPH + url) : new URL(url)
  } catch {
    throw new PlannerError('error', 'Invalid Microsoft Graph URL.')
  }
  if (resolved.origin !== GRAPH_ORIGIN) {
    throw new PlannerError('error', `Refused to send credentials to unexpected Graph origin: ${resolved.origin}`)
  }
  return resolved.toString()
}

/** Interpreta Retry-After em segundos ou HTTP-date (RFC 9110), com fallback seguro de 60s. */
export function parseRetryAfterSeconds(header: string | null, now = Date.now()): number {
  if (!header) return 60
  const trimmed = header.trim()
  if (!trimmed) return 60
  if (/^[+-]?\d+(\.\d+)?$/.test(trimmed)) {
    const seconds = Number(trimmed)
    if (!Number.isFinite(seconds) || seconds < 0) return 60
    return seconds === 0 ? 1 : Math.ceil(seconds)
  }
  const dateMs = Date.parse(trimmed)
  if (!Number.isNaN(dateMs)) {
    return Math.max(1, Math.ceil((dateMs - now) / 1000))
  }
  return 60
}

export function createGraph({
  auth,
  fetchImpl = globalThis.fetch,
  now = Date.now
}: {
  auth: Pick<Auth, 'getAccessToken'>
  fetchImpl?: typeof fetch
  now?: () => number
}) {
  async function request(
    url: string,
    init: { method?: 'GET' | 'PATCH'; headers?: Record<string, string>; body?: string } = {},
    retried = false
  ): Promise<any> {
    const target = resolveGraphUrl(url)
    const token = await auth.getAccessToken({ force: retried })
    let response: Response
    try {
      response = await fetchImpl(target, {
        method: init.method ?? 'GET',
        headers: {
          authorization: `Bearer ${token}`,
          accept: 'application/json',
          // Faz o Graph mandar `roster` em vez de `unknownFutureValue` no container dos planos.
          prefer: 'include-unknown-enum-members',
          ...init.headers
        },
        body: init.body,
        signal: AbortSignal.timeout(20_000)
      })
    } catch {
      throw new PlannerError('offline', MESSAGES.offline)
    }
    if (response.status === 401 && !retried) return request(url, init, true)
    if (response.status === 429 || response.status === 503) {
      const seconds = parseRetryAfterSeconds(response.headers.get('retry-after'), now())
      throw new PlannerError('throttled', `O Graph pediu para esperar ${seconds}s.`, seconds * 1000)
    }
    if (response.status === 204) return null
    const body: any = await response.json().catch(() => ({}))
    if (!response.ok) {
      if (response.status === 401) throw new PlannerError('unauthenticated', MESSAGES.unauthenticated)
      if (response.status === 403) {
        throw new PlannerError(
          'error',
          'Sem permissão no Graph (403). Confira se Tasks.ReadWrite foi consentida e reconecte.'
        )
      }
      if (response.status === 409 || response.status === 412) {
        throw new PlannerError(
          'conflict',
          'O card foi alterado no Planner antes desta atualização. Recarregando os dados mais recentes.'
        )
      }
      throw new PlannerError('error', `Graph ${response.status}: ${body?.error?.message ?? 'erro'}`)
    }
    return body
  }

  async function get(url: string): Promise<any> {
    return request(url)
  }

  /** Atualiza um recurso no Graph com concorrência otimista via If-Match (ETag). */
  async function patch(url: string, etag: string, payload: Record<string, unknown>): Promise<any> {
    if (!etag || !etag.trim()) {
      throw new PlannerError('conflict', 'Versão atual (ETag) ausente para edição segura. Recarregando o card.')
    }
    return request(url, {
      method: 'PATCH',
      headers: {
        'content-type': 'application/json',
        'if-match': etag
      },
      body: JSON.stringify(payload)
    })
  }

  /** Todas as páginas de uma coleção. */
  async function list(path: string): Promise<any[]> {
    const items: any[] = []
    let next: string | undefined = path
    for (let i = 0; next && i < MAX_PAGES; i++) {
      const body: any = await get(next)
      items.push(...(Array.isArray(body.value) ? body.value : []))
      const nextLink = body['@odata.nextLink']
      next = typeof nextLink === 'string' && nextLink.trim() ? nextLink : undefined
    }
    return items
  }

  return { get, list, patch }
}

export type Graph = ReturnType<typeof createGraph>
