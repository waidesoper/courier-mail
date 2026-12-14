/**
 * Entra ID sign-in for a Chrome extension.
 *
 * An extension cannot wait on a loopback HTTP listener, so the authorization-code + PKCE flow runs
 * through chrome.identity.launchWebAuthFlow and returns to
 * `https://<extension-id>.chromiumapp.org/`. That exact URI has to be registered on the Entra
 * application as a Single-page application redirect URI, which is what lets the token endpoint
 * accept the code from this origin. Because the ID of a side-loaded extension depends on where it
 * was loaded from, Settings shows the URI this build actually uses.
 *
 * Entra gives a refresh token from that redirect type a fixed 24-hour life that cannot be extended
 * (AADSTS700084), so a refresh failure is answered by running the authorization-code flow again with
 * `prompt=none` in a non-interactive window: it reuses the Microsoft 365 session already in the
 * browser, which signs the extension back in without asking for a password.
 */

/**
 * Delegated Microsoft Graph scopes. The `.Shared` scopes are what make shared/delegated mailboxes,
 * calendars and contacts work; `Mail.Send.Shared` is what allows send-as / send-on-behalf.
 */
export const GRAPH_SCOPES = [
  'User.Read',
  'Mail.ReadWrite',
  'Mail.Send',
  'Calendars.ReadWrite',
  'Contacts.ReadWrite',
  'Tasks.ReadWrite',
  // Outlook categories: reading a mailbox's master category list to suggest names. There is no
  // `MailboxSettings.ReadWrite.Shared` in Microsoft Graph, so this covers the signed-in user's
  // own mailbox only; delegated mailboxes fall back to suggestions from the message itself.
  'MailboxSettings.ReadWrite',
  'Mail.ReadWrite.Shared',
  'Mail.Send.Shared',
  'Calendars.ReadWrite.Shared',
  'Contacts.ReadWrite.Shared'
]

const AUTH_SCOPES = [...GRAPH_SCOPES, 'openid', 'profile', 'offline_access']

export type StoredTokens = {
  accountId: string
  clientId: string
  tenant: string
  accessToken: string
  refreshToken: string
  /** Epoch milliseconds. */
  expiresAt: number
  /** Sign-in name, sent as `login_hint` so a silent renewal can never pick another account. */
  username?: string
}

export type SignedInAccount = {
  id: string
  username: string
  tenantId: string
  name: string
}

type TokenResponse = {
  access_token?: string
  refresh_token?: string
  expires_in?: number
  id_token?: string
  error?: string
  error_description?: string
}

type IdTokenClaims = {
  oid?: string
  tid?: string
  preferred_username?: string
  upn?: string
  name?: string
}

/** The redirect URI Chrome gives this extension build. */
export function redirectUri(): string {
  return chrome.identity.getRedirectURL()
}

function authority(tenant: string): string {
  const value = (tenant || '').trim() || 'organizations'
  return `https://login.microsoftonline.com/${value}`
}

/**
 * Where a tenant administrator grants consent for every permission the app asks for. Useful because
 * many tenants block user consent, which otherwise leaves the app with AADSTS65001 and no way in.
 */
export function adminConsentUrl(clientId: string, tenant: string): string {
  const params = new URLSearchParams({ client_id: clientId })
  const redirect = redirectUri()
  if (redirect) params.set('redirect_uri', redirect)
  return `${authority(tenant)}/v2.0/adminconsent?${params.toString()}`
}

function base64Url(bytes: Uint8Array): string {
  let binary = ''
  for (const byte of bytes) binary += String.fromCharCode(byte)
  return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '')
}

async function createPkce(): Promise<{ verifier: string; challenge: string }> {
  const verifier = base64Url(crypto.getRandomValues(new Uint8Array(32)))
  const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier))
  return { verifier, challenge: base64Url(new Uint8Array(digest)) }
}

function decodeIdToken(token: string | undefined): IdTokenClaims {
  if (!token) return {}
  const part = token.split('.')[1]
  if (!part) return {}
  try {
    const base64 = part.replace(/-/g, '+').replace(/_/g, '/')
    const padded = base64.padEnd(Math.ceil(base64.length / 4) * 4, '=')
    const bytes = Uint8Array.from(atob(padded), (char) => char.charCodeAt(0))
    return JSON.parse(new TextDecoder().decode(bytes)) as IdTokenClaims
  } catch {
    return {}
  }
}

type AuthContext = { clientId?: string; tenant?: string; account?: string }

/** A friendly sign-in error that still carries Entra's own words, so callers can classify it. */
type AuthFailure = Error & { raw: string }

function friendlyAuthError(error: unknown, context: AuthContext = {}): AuthFailure {
  const raw = error instanceof Error ? error.message : String(error)
  const fail = (message: string): AuthFailure => Object.assign(new Error(message), { raw })
  const redirect = redirectUri()
  if (/AADSTS50011/.test(raw)) {
    return fail(
      `Sign-in failed: ${redirect} is not registered on this Entra application. Add it under Authentication → Add a platform → Single-page application.`
    )
  }
  if (/AADSTS900232[67]|cross-origin/i.test(raw)) {
    return fail(
      `Sign-in failed: ${redirect} has to be a Single-page application redirect URI so the extension is allowed to redeem the authorization code.`
    )
  }
  if (/AADSTS700016/.test(raw)) {
    return fail(
      'Sign-in failed: the application (client) ID was not found in this tenant. Check the client ID and tenant in Settings.'
    )
  }
  if (/AADSTS65001|AADSTS90094|consent/i.test(raw)) {
    const code = /AADSTS\d+/.exec(raw)?.[0] ?? 'AADSTS65001'
    const who = context.account ? ` for ${context.account}` : ''
    const link = context.clientId
      ? ` Grant it once at ${adminConsentUrl(context.clientId, context.tenant ?? '')} and sign in again from Settings.`
      : ' Ask a tenant administrator to grant admin consent, then sign in again from Settings.'
    return fail(`Microsoft 365 has not granted consent${who} (${code}).${link}`)
  }
  if (/AADSTS50020|AADSTS50034|AADSTS50126/.test(raw)) {
    return fail('Sign-in failed: that account cannot sign in to this tenant. Check the account and tenant settings.')
  }
  if (/user_cancelled|did not approve|closed by the user|canceled|cancelled/i.test(raw)) {
    return fail('Sign-in was cancelled.')
  }
  if (/The user did not approve access/i.test(raw)) {
    return fail('Sign-in was cancelled.')
  }
  return fail(`Sign-in failed: ${raw}`)
}

async function requestToken(
  form: URLSearchParams,
  tenant: string,
  context: AuthContext = {}
): Promise<TokenResponse> {
  const where: AuthContext = { ...context, tenant }
  let response: Response
  try {
    response = await fetch(`${authority(tenant)}/oauth2/v2.0/token`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: form.toString()
    })
  } catch (error) {
    throw friendlyAuthError(error, where)
  }
  const payload = (await response.json().catch(() => ({}))) as TokenResponse
  if (!response.ok || payload.error) {
    throw friendlyAuthError(
      new Error(`${payload.error ?? `HTTP ${response.status}`}: ${payload.error_description ?? ''}`),
      where
    )
  }
  return payload
}

type AuthFlowOptions = {
  /** `none` reuses the Microsoft 365 session in the browser instead of showing the account picker. */
  prompt: 'none' | 'select_account'
  interactive: boolean
  /** The account a silent flow must answer for, so it cannot come back with a different one. */
  loginHint?: string
}

/** Runs the authorization-code + PKCE flow and returns tokens plus the account they belong to. */
async function runAuthFlow(
  clientId: string,
  tenant: string,
  options: AuthFlowOptions
): Promise<{ tokens: StoredTokens; account: SignedInAccount }> {
  if (!clientId) {
    throw new Error('Add your Entra application (client) ID in Settings before signing in.')
  }
  const redirect = redirectUri()
  const { verifier, challenge } = await createPkce()
  const state = crypto.randomUUID()

  const search = new URLSearchParams({
    client_id: clientId,
    response_type: 'code',
    redirect_uri: redirect,
    response_mode: 'query',
    scope: AUTH_SCOPES.join(' '),
    state,
    code_challenge: challenge,
    code_challenge_method: 'S256',
    prompt: options.prompt
  })
  if (options.loginHint) search.set('login_hint', options.loginHint)

  const authorize = new URL(`${authority(tenant)}/oauth2/v2.0/authorize`)
  authorize.search = search.toString()

  let callback: string | undefined
  try {
    callback = await chrome.identity.launchWebAuthFlow({
      url: authorize.toString(),
      interactive: options.interactive
    })
  } catch (error) {
    throw friendlyAuthError(error, { clientId, tenant })
  }
  if (!callback) throw new Error('Sign-in was cancelled.')

  const returned = new URL(callback)
  const params = returned.searchParams
  const errorCode = params.get('error')
  if (errorCode) {
    throw friendlyAuthError(
      new Error(`${errorCode}: ${params.get('error_description') ?? params.get('error_subcode') ?? ''}`),
      { clientId, tenant }
    )
  }
  if (params.get('state') !== state) {
    throw new Error('Sign-in failed: the response did not match this request. Try again.')
  }
  const code = params.get('code')
  if (!code) throw new Error('Sign-in failed: Microsoft did not return an authorization code.')

  const token = await requestToken(
    new URLSearchParams({
      client_id: clientId,
      grant_type: 'authorization_code',
      code,
      redirect_uri: redirect,
      code_verifier: verifier,
      scope: AUTH_SCOPES.join(' ')
    }),
    tenant,
    { clientId }
  )
  if (!token.access_token) throw new Error('Sign-in failed: Microsoft returned no access token.')

  const claims = decodeIdToken(token.id_token)
  const username = claims.preferred_username || claims.upn || ''
  const accountId =
    claims.oid && claims.tid ? `${claims.tid}:${claims.oid}` : username.toLowerCase() || crypto.randomUUID()

  return {
    tokens: {
      accountId,
      clientId,
      tenant: (tenant || '').trim() || 'organizations',
      accessToken: token.access_token,
      refreshToken: token.refresh_token ?? '',
      expiresAt: Date.now() + (token.expires_in ?? 3600) * 1000,
      username
    },
    account: {
      id: accountId,
      username,
      tenantId: claims.tid ?? '',
      name: claims.name ?? ''
    }
  }
}

/** The interactive sign-in from Settings: shows the Microsoft account picker. */
export async function signIn(
  clientId: string,
  tenant: string
): Promise<{ tokens: StoredTokens; account: SignedInAccount }> {
  return runAuthFlow(clientId, tenant, { prompt: 'select_account', interactive: true })
}

const EXPIRED_SESSION_MESSAGE =
  'Your Microsoft 365 session expired after 24 hours. Sign in again from Settings — Courier cannot reopen it without the Microsoft 365 session this browser already has.'

/** One silent renewal per account at a time: the app fires many Graph calls from one refresh. */
const renewals = new Map<string, Promise<{ accessToken: string; tokens: StoredTokens }>>()
/** A failed attempt waits before the next one; background polling would otherwise retry every minute. */
const renewalFailedAt = new Map<string, number>()
const RENEWAL_RETRY_MS = 5 * 60_000

/**
 * True when Entra rejected the refresh token itself (ExpiredOrRevokedGrant, the SPA 24-hour cap, a
 * revoked session) rather than the request failing to reach the token endpoint.
 */
function isExpiredSessionError(error: unknown): boolean {
  const raw =
    (error as Partial<AuthFailure>).raw ?? (error instanceof Error ? error.message : String(error))
  return /invalid_grant|AADSTS70008[24]|AADSTS50173|AADSTS70043/i.test(raw)
}

async function renewSilently(tokens: StoredTokens): Promise<{ accessToken: string; tokens: StoredTokens }> {
  try {
    const renewed = await runAuthFlow(tokens.clientId, tokens.tenant, {
      prompt: 'none',
      interactive: false,
      loginHint: tokens.username
    })
    if (renewed.account.id !== tokens.accountId) {
      throw new Error('Silent sign-in answered for a different account.')
    }
    return { accessToken: renewed.tokens.accessToken, tokens: renewed.tokens }
  } catch {
    throw new Error(EXPIRED_SESSION_MESSAGE)
  }
}

/** Reuses one renewal that is already running instead of opening a second silent flow. */
function renewSession(tokens: StoredTokens): Promise<{ accessToken: string; tokens: StoredTokens }> {
  const running = renewals.get(tokens.accountId)
  if (running) return running
  const failedAt = renewalFailedAt.get(tokens.accountId)
  if (failedAt && Date.now() - failedAt < RENEWAL_RETRY_MS) {
    return Promise.reject(new Error(EXPIRED_SESSION_MESSAGE))
  }
  const attempt = renewSilently(tokens)
    .then((result) => {
      renewalFailedAt.delete(tokens.accountId)
      return result
    })
    .catch((error: unknown) => {
      renewalFailedAt.set(tokens.accountId, Date.now())
      throw error
    })
    .finally(() => renewals.delete(tokens.accountId))
  renewals.set(tokens.accountId, attempt)
  return attempt
}

/**
 * Returns a usable access token, refreshing it when it is about to expire. The returned tokens are
 * the caller's to persist, since refreshed refresh tokens rotate.
 */
export async function accessTokenFor(
  tokens: StoredTokens
): Promise<{ accessToken: string; tokens: StoredTokens }> {
  if (tokens.accessToken && Date.now() < tokens.expiresAt - 60_000) {
    return { accessToken: tokens.accessToken, tokens }
  }
  if (!tokens.refreshToken) {
    throw new Error('Your Microsoft 365 session expired. Sign in again from Settings.')
  }
  let payload: TokenResponse
  try {
    // Deliberately no `scope` here: a refresh token may only be redeemed for scopes that were
    // already consented. Sending the full list after the requested permissions change makes Entra
    // answer AADSTS65001 ("consent is required") even though the session itself is still valid.
    payload = await requestToken(
      new URLSearchParams({
        client_id: tokens.clientId,
        grant_type: 'refresh_token',
        refresh_token: tokens.refreshToken
      }),
      tokens.tenant,
      { clientId: tokens.clientId }
    )
  } catch (error) {
    // Entra will not extend a refresh token minted for an SPA redirect past 24 hours, so a rejected
    // token needs a new authorization-code flow rather than another refresh.
    if (!isExpiredSessionError(error)) throw error
    return await renewSession(tokens)
  }
  if (!payload.access_token) {
    throw new Error('Your Microsoft 365 session expired. Sign in again from Settings.')
  }
  const next: StoredTokens = {
    ...tokens,
    accessToken: payload.access_token,
    refreshToken: payload.refresh_token ?? tokens.refreshToken,
    expiresAt: Date.now() + (payload.expires_in ?? 3600) * 1000
  }
  return { accessToken: next.accessToken, tokens: next }
}
