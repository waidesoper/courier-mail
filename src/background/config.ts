import type {
  AccountConfig,
  AppConfig,
  ConfigPatch,
  FavouriteFolder,
  MailTemplate,
  SignatureSet,
  QuickAction,
  SendAsIdentity,
  SharedMailbox
} from '@shared/types'
import { normalizeShortcut } from '@shared/shortcut'
import type { StoredTokens } from './auth'

/**
 * Extension-local state: application registration, accounts and delegation settings live under
 * `config` in chrome.storage.local; each account's tokens live under `tokens:<accountId>`.
 */

const CONFIG_KEY = 'config'
const TOKEN_PREFIX = 'tokens:'
/** Per-account settings (delegation, pinned folders) set aside at sign-out and restored at sign-in. */
const DELEGATION_PREFIX = 'delegation:'

const DEFAULTS: AppConfig = {
  clientId: '',
  tenant: 'organizations',
  signature: '',
  signatures: { new: '', reply: '', forward: '' },
  activeAccountId: null,
  accounts: [],
  favourites: [],
  quickActions: [],
  templates: [],
  trustedSenders: []
}

function cleanAddress(value: unknown): string {
  return typeof value === 'string' ? value.trim().toLowerCase() : ''
}

function cleanText(value: unknown): string {
  return typeof value === 'string' ? value : ''
}

function normalizeSharedMailboxes(value: unknown): SharedMailbox[] {
  if (!Array.isArray(value)) return []
  const seen = new Set<string>()
  const out: SharedMailbox[] = []
  for (const item of value) {
    const address = cleanAddress((item as SharedMailbox)?.address)
    if (!address || seen.has(address)) continue
    seen.add(address)
    out.push({ address, displayName: cleanText((item as SharedMailbox)?.displayName) || address })
  }
  return out
}

function normalizeSendAs(value: unknown): SendAsIdentity[] {
  if (!Array.isArray(value)) return []
  const seen = new Set<string>()
  const out: SendAsIdentity[] = []
  for (const item of value) {
    const address = cleanAddress((item as SendAsIdentity)?.address)
    if (!address || seen.has(address)) continue
    seen.add(address)
    out.push({ address, displayName: cleanText((item as SendAsIdentity)?.displayName) || address })
  }
  return out
}

function normalizeFavourites(value: unknown): FavouriteFolder[] {
  if (!Array.isArray(value)) return []
  const seen = new Set<string>()
  const out: FavouriteFolder[] = []
  for (const item of value) {
    const raw = item as Partial<FavouriteFolder> | null
    const accountId = cleanText(raw?.accountId).trim()
    const folderId = cleanText(raw?.folderId).trim()
    if (!accountId || !folderId) continue
    const mailbox = cleanAddress(raw?.mailbox)
    const key = cleanText(raw?.key).trim() || `${accountId}|${mailbox}|${folderId}`
    if (seen.has(key)) continue
    seen.add(key)
    out.push({
      key,
      accountId,
      mailbox,
      folderId,
      displayName: cleanText(raw?.displayName).trim() || 'Folder',
      wellKnown: typeof raw?.wellKnown === 'string' ? raw.wellKnown : null
    })
  }
  return out
}

function normalizeQuickActions(value: unknown): QuickAction[] {
  if (!Array.isArray(value)) return []
  const seen = new Set<string>()
  const out: QuickAction[] = []
  for (const item of value) {
    const raw = item as Partial<QuickAction> | null
    const id = cleanText(raw?.id).trim()
    if (!id || seen.has(id)) continue
    seen.add(id)
    out.push({
      id,
      name: cleanText(raw?.name).trim() || 'Quick action',
      forwardTo: Array.isArray(raw?.forwardTo)
        ? raw.forwardTo.map((address) => cleanAddress(address)).filter((address) => address.includes('@'))
        : [],
      mailbox: cleanAddress(raw?.mailbox),
      folderId: typeof raw?.folderId === 'string' && raw.folderId ? raw.folderId : null,
      folderName: cleanText(raw?.folderName).trim(),
      url: cleanText(raw?.url).trim(),
      method: raw?.method === 'GET' ? 'GET' : 'POST',
      body: cleanText(raw?.body),
      shortcut: normalizeShortcut(raw?.shortcut)
    })
  }
  return out
}

function normalizeTrustedSenders(value: unknown): string[] {
  if (!Array.isArray(value)) return []
  const seen = new Set<string>()
  const out: string[] = []
  for (const item of value) {
    const entry = typeof item === 'string' ? item.trim().toLowerCase() : ''
    const at = entry.indexOf('@')
    if (at < 0) continue
    // Either a full address, or a domain written as @example.com with something after the @.
    if (at === 0 ? entry.length < 3 : !/^[^\s@]+@[^\s@]+$/.test(entry)) continue
    if (seen.has(entry)) continue
    seen.add(entry)
    out.push(entry)
  }
  return out
}

function normalizeAccount(raw: Partial<AccountConfig>): AccountConfig {
  return {
    id: cleanText(raw.id),
    username: cleanText(raw.username),
    displayName: cleanText(raw.displayName) || cleanText(raw.address),
    address: cleanAddress(raw.address),
    tenantId: cleanText(raw.tenantId),
    sharedMailboxes: normalizeSharedMailboxes(raw.sharedMailboxes),
    sendAsIdentities: normalizeSendAs(raw.sendAsIdentities)
  }
}

/**
 * One signature per mode. Anything missing (including configs saved before this existed) inherits the
 * single legacy `signature`, so existing installations keep working without a migration step.
 */
function normalizeSignatures(raw: Partial<AppConfig>): SignatureSet {
  const fallback = cleanText(raw.signature)
  const stored = (raw.signatures ?? {}) as Partial<SignatureSet>
  return {
    new: typeof stored.new === 'string' ? stored.new : fallback,
    reply: typeof stored.reply === 'string' ? stored.reply : fallback,
    forward: typeof stored.forward === 'string' ? stored.forward : fallback
  }
}

function normalize(raw: Partial<AppConfig>): AppConfig {
  const accounts = Array.isArray(raw.accounts)
    ? raw.accounts.map(normalizeAccount).filter((account) => account.id && account.address)
    : []
  const activeAccountId =
    typeof raw.activeAccountId === 'string' && accounts.some((item) => item.id === raw.activeAccountId)
      ? raw.activeAccountId
      : accounts[0]?.id ?? null
  return {
    clientId: cleanText(raw.clientId).trim(),
    tenant: cleanText(raw.tenant).trim() || DEFAULTS.tenant,
    signature: cleanText(raw.signature),
    signatures: normalizeSignatures(raw),
    activeAccountId,
    accounts,
    favourites: normalizeFavourites(raw.favourites),
    quickActions: normalizeQuickActions(raw.quickActions),
    templates: normalizeTemplates(raw.templates),
    trustedSenders: normalizeTrustedSenders(raw.trustedSenders)
  }
}

export async function loadConfig(): Promise<AppConfig> {
  const stored = await chrome.storage.local.get(CONFIG_KEY)
  return normalize((stored[CONFIG_KEY] ?? {}) as Partial<AppConfig>)
}

async function persist(next: AppConfig): Promise<AppConfig> {
  await chrome.storage.local.set({ [CONFIG_KEY]: next })
  return next
}

export async function saveConfig(patch: ConfigPatch): Promise<AppConfig> {
  const current = await loadConfig()
  const allowed: ConfigPatch = {}
  if (typeof patch.clientId === 'string') allowed.clientId = patch.clientId.trim()
  if (typeof patch.tenant === 'string') allowed.tenant = patch.tenant.trim() || DEFAULTS.tenant
  if (typeof patch.signature === 'string') allowed.signature = patch.signature
  if (patch.signatures) allowed.signatures = patch.signatures
  if (typeof patch.activeAccountId === 'string' || patch.activeAccountId === null) {
    allowed.activeAccountId = patch.activeAccountId
  }
  if (Array.isArray(patch.trustedSenders)) allowed.trustedSenders = patch.trustedSenders
  return persist(normalize({ ...current, ...allowed }))
}

export async function updateAccount(accountId: string, patch: Partial<AccountConfig>): Promise<AppConfig> {
  const current = await loadConfig()
  const accounts = current.accounts.map((account) =>
    account.id === accountId ? normalizeAccount({ ...account, ...patch, id: account.id }) : account
  )
  return persist(normalize({ ...current, accounts }))
}

/** What an account keeps across a sign-out: who it may read and send as, and its pinned folders. */
type RememberedSettings = {
  sharedMailboxes: SharedMailbox[]
  sendAsIdentities: SendAsIdentity[]
  favourites: FavouriteFolder[]
}

/** Pulls the settings set aside when this account last signed out, if there are any. */
async function takeRememberedSettings(accountId: string): Promise<RememberedSettings | null> {
  const key = `${DELEGATION_PREFIX}${accountId}`
  const stored = await chrome.storage.local.get(key)
  const saved = stored[key] as Partial<RememberedSettings> | undefined
  if (!saved) return null
  await chrome.storage.local.remove(key)
  return {
    sharedMailboxes: normalizeSharedMailboxes(saved.sharedMailboxes),
    sendAsIdentities: normalizeSendAs(saved.sendAsIdentities),
    favourites: normalizeFavourites(saved.favourites)
  }
}

/** Adds an account after a successful sign-in, keeping any delegation settings already configured. */
export async function upsertAccount(account: AccountConfig): Promise<AppConfig> {
  const current = await loadConfig()
  const existing = current.accounts.find((item) => item.id === account.id)
  // Nothing is stored for an account that is still signed in; its own settings already count.
  const remembered = existing ? null : await takeRememberedSettings(account.id)
  const merged = existing
    ? normalizeAccount({
        ...account,
        sharedMailboxes: existing.sharedMailboxes,
        sendAsIdentities: existing.sendAsIdentities
      })
    : normalizeAccount({
        ...account,
        sharedMailboxes: remembered?.sharedMailboxes ?? account.sharedMailboxes,
        sendAsIdentities: remembered?.sendAsIdentities ?? account.sendAsIdentities
      })
  const accounts = [...current.accounts.filter((item) => item.id !== account.id), merged]
  const favourites = remembered
    ? normalizeFavourites([
        ...current.favourites.filter((item) => item.accountId !== account.id),
        ...remembered.favourites
      ])
    : current.favourites
  return persist(normalize({ ...current, accounts, favourites, activeAccountId: merged.id }))
}

export async function removeAccount(accountId: string): Promise<AppConfig> {
  const current = await loadConfig()
  const removed = current.accounts.find((item) => item.id === accountId)
  // Signing out only ends the session; the delegated mailboxes, send-as addresses and pinned folders
  // the user set up are kept aside and handed back to the same account on its next sign-in.
  if (removed) {
    await chrome.storage.local.set({
      [`${DELEGATION_PREFIX}${accountId}`]: {
        sharedMailboxes: removed.sharedMailboxes,
        sendAsIdentities: removed.sendAsIdentities,
        favourites: current.favourites.filter((item) => item.accountId === accountId)
      } satisfies RememberedSettings
    })
  }
  const accounts = current.accounts.filter((item) => item.id !== accountId)
  const activeAccountId =
    current.activeAccountId === accountId ? accounts[0]?.id ?? null : current.activeAccountId
  const favourites = current.favourites.filter((item) => item.accountId !== accountId)
  return persist(normalize({ ...current, accounts, activeAccountId, favourites }))
}

/** Applies a new display order, keeping the stored favourites instead of trusting the whole list. */
export async function reorderFavourites(keys: string[]): Promise<AppConfig> {
  const current = await loadConfig()
  const remaining = new Map(current.favourites.map((item) => [item.key, item]))
  const ordered: FavouriteFolder[] = []
  for (const key of keys) {
    const item = remaining.get(key)
    if (!item) continue
    ordered.push(item)
    remaining.delete(key)
  }
  for (const item of remaining.values()) ordered.push(item)
  return persist(normalize({ ...current, favourites: ordered }))
}

export async function addFavourite(favourite: FavouriteFolder): Promise<AppConfig> {
  const current = await loadConfig()
  const favourites = normalizeFavourites([...current.favourites, favourite])
  return persist(normalize({ ...current, favourites }))
}

function normalizeTemplates(value: unknown): MailTemplate[] {
  if (!Array.isArray(value)) return []
  const seen = new Set<string>()
  const out: MailTemplate[] = []
  for (const item of value) {
    const raw = item as Partial<MailTemplate> | null
    const id = cleanText(raw?.id).trim()
    if (!id || seen.has(id)) continue
    seen.add(id)
    out.push({
      id,
      name: cleanText(raw?.name).trim() || 'Template',
      subject: cleanText(raw?.subject).trim(),
      body: typeof raw?.body === 'string' ? raw.body : ''
    })
  }
  return out
}

export async function saveTemplate(template: MailTemplate): Promise<AppConfig> {
  const current = await loadConfig()
  const others = current.templates.filter((item) => item.id !== template.id)
  const templates = normalizeTemplates([...others, template])
  return persist(normalize({ ...current, templates }))
}

export async function removeTemplate(id: string): Promise<AppConfig> {
  const current = await loadConfig()
  const templates = current.templates.filter((item) => item.id !== id)
  return persist(normalize({ ...current, templates }))
}

export async function saveQuickAction(action: QuickAction): Promise<AppConfig> {
  const current = await loadConfig()
  const others = current.quickActions.filter((item) => item.id !== action.id)
  const quickActions = normalizeQuickActions([...others, action])
  return persist(normalize({ ...current, quickActions }))
}

export async function removeQuickAction(id: string): Promise<AppConfig> {
  const current = await loadConfig()
  const quickActions = current.quickActions.filter((item) => item.id !== id)
  return persist(normalize({ ...current, quickActions }))
}

export async function removeFavourite(key: string): Promise<AppConfig> {
  const current = await loadConfig()
  const favourites = current.favourites.filter((item) => item.key !== key)
  return persist(normalize({ ...current, favourites }))
}

export async function loadTokens(accountId: string): Promise<StoredTokens | null> {
  const key = `${TOKEN_PREFIX}${accountId}`
  const stored = await chrome.storage.local.get(key)
  return (stored[key] as StoredTokens | undefined) ?? null
}

export async function saveTokens(tokens: StoredTokens): Promise<void> {
  await chrome.storage.local.set({ [`${TOKEN_PREFIX}${tokens.accountId}`]: tokens })
}

export async function deleteTokens(accountId: string): Promise<void> {
  await chrome.storage.local.remove(`${TOKEN_PREFIX}${accountId}`)
}
