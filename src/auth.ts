// Login no Microsoft Entra: Authorization Code com PKCE e retorno local (loopback), para um
// registro de app do tipo "cliente público" (Mobile and desktop applications), sem client secret.
// Modelo: backends/google/auth.mjs do plugin bautistapessagno.calendar.
//
// start() monta a URL de autorização e abre um servidor em localhost que espera o retorno do
// Entra. O painel abre a URL no navegador com um clique. Os tokens ficam num único segredo JSON
// em orca.secrets (secrets:own, cifrado pelo Keychain); client ID e tenant ficam nas settings.
// Se o sistema não tiver chaveiro, os tokens ficam só na memória do worker.
import { createHash, randomBytes } from 'node:crypto'
import { createServer, type Server } from 'node:http'
import type { AuthInfo, LoginStatus } from './protocol'

/** Leitura/escrita delegada no Planner + perfil básico (nomes/fotos) sem escopos amplos *.All. */
export const SCOPES = [
  'https://graph.microsoft.com/Tasks.ReadWrite',
  'https://graph.microsoft.com/User.ReadBasic.All',
  'offline_access'
]
export const DEFAULT_PORT = 43120
export const TOKENS_KEY = 'entra.tokens'

const LOGIN_TIMEOUT_MS = 3 * 60_000
const REFRESH_EARLY_MS = 60_000
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i

export class PlannerError extends Error {
  constructor(
    public code: 'needs-setup' | 'unauthenticated' | 'offline' | 'error' | 'invalid' | 'throttled' | 'conflict',
    message: string,
    public retryAfterMs?: number,
    public httpStatus?: number
  ) {
    super(message)
  }
}

export const MESSAGES = {
  needsSetup: 'Informe o client ID e o tenant do registro de app no Entra e conecte.',
  unauthenticated: 'O login expirou ou foi revogado. Conecte de novo.',
  offline: 'Sem conexão com a Microsoft. Tentando de novo em breve.'
}

interface Tokens {
  access_token: string
  refresh_token?: string
  expires_at: number
  authorized_at: number
  scopes: string
  client_id: string
  tenant_id: string
}

type Store = {
  get(key: string): Promise<unknown>
  set(key: string, value: any): Promise<void>
  delete?(key: string): Promise<void>
}

export interface AuthDeps {
  settings: Store
  secrets: { get(k: string): Promise<string | null>; set(k: string, v: string): Promise<void>; delete(k: string): Promise<void> }
  protection?: () => Promise<string>
  fetchImpl?: typeof fetch
  now?: () => number
  listen?: typeof listenLoopback
}

const base64url = (b: Buffer) => b.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '')
const escapeHtml = (t: string) => t.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!)
const page = (title: string, body: string) =>
  `<!doctype html><meta charset="utf-8"><title>${escapeHtml(title)}</title>` +
  `<body style="font:15px system-ui;margin:20vh auto;max-width:28em;text-align:center">` +
  `<h1 style="font-size:20px">${escapeHtml(title)}</h1><p>${escapeHtml(body)}</p></body>`

export function createAuth(deps: AuthDeps) {
  const { settings, secrets } = deps
  const fetchImpl = deps.fetchImpl ?? globalThis.fetch
  const now = deps.now ?? Date.now
  const listen = deps.listen ?? listenLoopback
  let memory: Tokens | null = null
  let memoryOnly = false
  let refreshing: Promise<string> | null = null
  let login: any = null
  let result: LoginStatus = { status: 'idle' }

  const setting = async (key: string) => {
    const v = await Promise.resolve(settings.get(key)).catch(() => undefined)
    return typeof v === 'string' ? v.trim() : ''
  }
  const port = async () => {
    const v = Number(await Promise.resolve(settings.get('redirectPort')).catch(() => undefined))
    return Number.isInteger(v) && v >= 1024 && v <= 65535 ? v : DEFAULT_PORT
  }
  const redirectUriFor = (p: number) => `http://localhost:${p}/callback`
  const endpoint = (tenant: string, path: string) => `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/${path}`

  const load = async (): Promise<Tokens | null> => {
    if (memory || memoryOnly) return memory
    const raw = await Promise.resolve(secrets.get(TOKENS_KEY)).catch(() => null)
    try {
      memory = raw ? JSON.parse(raw) : null
    } catch {
      memory = null
    }
    return memory
  }
  const save = async (t: Tokens) => {
    memory = t
    try {
      await secrets.set(TOKENS_KEY, JSON.stringify(t))
      memoryOnly = false
    } catch {
      memoryOnly = true
    }
  }
  const forget = async () => {
    memory = null
    memoryOnly = false
    await Promise.resolve(secrets.delete(TOKENS_KEY)).catch(() => {})
  }

  const post = async (url: string, form: Record<string, string>) => {
    let response: Response
    try {
      response = await fetchImpl(url, {
        method: 'POST',
        headers: { 'content-type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams(form).toString(),
        signal: AbortSignal.timeout(15_000)
      })
    } catch (error) {
      throw new PlannerError('offline', MESSAGES.offline)
    }
    const body: any = await response.json().catch(() => ({}))
    return { ok: response.ok, body: body ?? {} }
  }

  const tokensFrom = (body: any, prev: Tokens | null, clientId: string, tenantId: string): Tokens => ({
    access_token: body.access_token,
    // O Entra gira o refresh token: guarde sempre o novo.
    refresh_token: body.refresh_token ?? prev?.refresh_token,
    expires_at: now() + Number(body.expires_in ?? 3600) * 1000,
    authorized_at: prev?.authorized_at ?? now(),
    scopes: body.scope ?? prev?.scopes ?? '',
    client_id: clientId,
    tenant_id: tenantId
  })

  const refresh = async (t: Tokens): Promise<string> => {
    const { ok, body } = await post(endpoint(t.tenant_id, 'token'), {
      grant_type: 'refresh_token',
      refresh_token: t.refresh_token!,
      client_id: t.client_id,
      scope: SCOPES.join(' ')
    })
    if (ok && body.access_token) {
      const next = tokensFrom(body, t, t.client_id, t.tenant_id)
      await save(next)
      return next.access_token
    }
    if (['invalid_grant', 'invalid_client', 'unauthorized_client', 'interaction_required'].includes(body.error)) {
      await forget()
      throw new PlannerError('unauthenticated', MESSAGES.unauthenticated)
    }
    throw new PlannerError('error', `O Entra não renovou o login: ${String(body.error_description ?? body.error ?? 'erro desconhecido').split('\r\n')[0]}`)
  }

  async function getAccessToken({ force = false } = {}): Promise<string> {
    const clientId = await setting('clientId')
    const tenantId = await setting('tenantId')
    if (!clientId || !tenantId) throw new PlannerError('needs-setup', MESSAGES.needsSetup)
    const t = await load()
    if (!t?.access_token || t.client_id !== clientId || t.tenant_id !== tenantId) throw new PlannerError('needs-setup', MESSAGES.needsSetup)
    if (!force && t.expires_at - REFRESH_EARLY_MS > now()) return t.access_token
    if (!t.refresh_token) {
      await forget()
      throw new PlannerError('unauthenticated', MESSAGES.unauthenticated)
    }
    refreshing ??= refresh(t).finally(() => {
      refreshing = null
    })
    return refreshing
  }

  const closeLogin = ({ keepServer = false } = {}) => {
    if (!login) return
    clearTimeout(login.timer)
    if (!keepServer) login.server.close()
    login = null
  }
  const armTimeout = () => {
    clearTimeout(login.timer)
    login.timer = setTimeout(() => {
      closeLogin()
      result = { status: 'failed', message: 'O login expirou. Clique em Conectar de novo.' }
    }, LOGIN_TIMEOUT_MS)
    login.timer.unref?.()
  }

  let onConnected: (() => void) | null = null

  const onCallback = async (query: URLSearchParams, current: any) => {
    if (query.get('state') !== current.state) return { status: 400, html: page('Link de login antigo', 'Comece o login de novo pelo Orca.') }
    if (login === current) closeLogin({ keepServer: true })
    const error = query.get('error')
    if (error) {
      const desc = (query.get('error_description') ?? '').split('\r\n')[0].slice(0, 200)
      result = { status: 'failed', message: error === 'access_denied' ? 'Você recusou o login.' : `Login falhou: ${error}. ${desc}` }
      return { status: 200, close: true, html: page('Não conectado', `${result.message} Pode fechar esta aba.`) }
    }
    const code = query.get('code')?.trim()
    if (!code) {
      result = { status: 'failed', message: 'Login falhou: resposta sem código de autorização.' }
      return { status: 400, close: true, html: page('Não conectado', `${result.message} Volte ao Orca e tente de novo.`) }
    }
    const { ok, body } = await post(endpoint(current.tenantId, 'token'), {
      grant_type: 'authorization_code',
      code,
      redirect_uri: current.redirectUri,
      client_id: current.clientId,
      code_verifier: current.verifier,
      scope: SCOPES.join(' ')
    }).catch((e: Error) => ({ ok: false, body: { error_description: e.message } as any }))
    if (!ok || !body.access_token) {
      result = { status: 'failed', message: `Login falhou: ${String(body.error_description ?? body.error ?? 'sem token').split('\r\n')[0]}` }
      return { status: 502, close: true, html: page('Não conectado', `${result.message} Volte ao Orca e tente de novo.`) }
    }
    await save({ ...tokensFrom(body, null, current.clientId, current.tenantId), authorized_at: now() })
    result = { status: 'connected' }
    onConnected?.()
    return { status: 200, close: true, html: page('Conectado', 'Volte ao Orca. Pode fechar esta aba.') }
  }

  return {
    getAccessToken,
    onConnected(fn: () => void) {
      onConnected = fn
    },

    async start({ clientId: newId, tenantId: newTenant }: { clientId?: string; tenantId?: string } = {}) {
      if (newId !== undefined && String(newId).trim()) {
        const v = String(newId).trim()
        if (!GUID.test(v)) throw new PlannerError('invalid', 'O client ID é um GUID (Application (client) ID do registro de app).')
        if (v !== (await setting('clientId'))) await settings.set('clientId', v)
      }
      if (newTenant !== undefined && String(newTenant).trim()) {
        const v = String(newTenant).trim()
        if (!GUID.test(v)) throw new PlannerError('invalid', 'O tenant é um GUID (Directory (tenant) ID). Use o ID, não o domínio.')
        if (v !== (await setting('tenantId'))) await settings.set('tenantId', v)
      }
      const clientId = await setting('clientId')
      const tenantId = await setting('tenantId')
      if (!clientId || !tenantId) throw new PlannerError('needs-setup', MESSAGES.needsSetup)
      const wanted = await port()
      if (login && login.clientId === clientId && login.tenantId === tenantId && login.port === wanted) {
        armTimeout()
        return { url: login.url as string }
      }
      closeLogin()
      const verifier = base64url(randomBytes(48))
      const state = base64url(randomBytes(16))
      const current: any = { clientId, tenantId, port: wanted, verifier, state }
      current.server = await listen(wanted, (q) => onCallback(q, current))
      current.redirectUri = redirectUriFor(wanted)
      const url = new URL(endpoint(tenantId, 'authorize'))
      url.search = new URLSearchParams({
        client_id: clientId,
        response_type: 'code',
        redirect_uri: current.redirectUri,
        response_mode: 'query',
        scope: SCOPES.join(' '),
        code_challenge_method: 'S256',
        code_challenge: base64url(createHash('sha256').update(verifier).digest()),
        state,
        prompt: 'select_account'
      }).toString()
      current.url = url.toString()
      login = current
      result = { status: 'pending' }
      armTimeout()
      return { url: current.url as string }
    },

    async status(): Promise<LoginStatus> {
      if (login) armTimeout()
      return result
    },

    async info(): Promise<AuthInfo> {
      const t = await load()
      const clientId = await setting('clientId')
      const tenantId = await setting('tenantId')
      const connected = Boolean(t?.access_token || t?.refresh_token) && t!.client_id === clientId && t!.tenant_id === tenantId
      return {
        clientId: clientId || null,
        tenantId: tenantId || null,
        connected,
        authorizedAt: connected ? t!.authorized_at : null,
        scopes: connected ? t!.scopes : '',
        redirectUri: redirectUriFor(await port()),
        protection: memoryOnly ? 'unavailable' : await Promise.resolve(deps.protection?.() ?? 'os-keyring').catch(() => 'unavailable')
      }
    },

    async disconnect() {
      closeLogin()
      result = { status: 'idle' }
      await forget()
    },

    close: closeLogin
  }
}

export type Auth = ReturnType<typeof createAuth>

type Handler = (q: URLSearchParams) => Promise<{ status: number; html: string; close?: boolean }>

/**
 * Servidor de uma rota em localhost. O navegador pode resolver `localhost` para 127.0.0.1 ou ::1,
 * então escuta nos dois (o ::1 é opcional). `close` desliga depois de responder.
 */
export function listenLoopback(port: number, handle: Handler): Promise<{ close: () => void }> {
  const servers: Server[] = []
  const shutdown = () => {
    for (const s of servers) {
      s.close()
      s.closeAllConnections?.()
    }
  }
  const make = () =>
    createServer(async (req, res) => {
      const url = new URL(req.url ?? '/', 'http://localhost')
      const { status, html, close } =
        url.pathname === '/callback'
          ? await handle(url.searchParams).catch(() => ({ status: 500, html: page('Algo deu errado', 'Volte ao Orca e tente de novo.'), close: false }))
          : { status: 404, html: page('Não encontrado', ''), close: false }
      res.writeHead(status, { 'content-type': 'text/html; charset=utf-8', connection: 'close' })
      res.end(html, () => {
        if (close) shutdown()
      })
    })
  const bind = (host: string, required: boolean) =>
    new Promise<void>((resolve, reject) => {
      const s = make()
      s.once('error', (error: any) => {
        if (!required) return resolve()
        reject(
          new PlannerError(
            'error',
            error?.code === 'EADDRINUSE'
              ? `A porta ${port} está em uso. Troque a "Porta do login" nas configurações do plugin e no registro do app.`
              : `Não deu para esperar o login: ${error?.message ?? error}`
          )
        )
      })
      s.listen(port, host, () => {
        servers.push(s)
        resolve()
      })
    })
  return bind('127.0.0.1', true)
    .then(() => bind('::1', false))
    .then(() => ({ close: shutdown }))
}
