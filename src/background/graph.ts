import type {
  AdvancedSearch,
  Attendee,
  CalendarEvent,
  CalendarSource,
  CategoryInfo,
  ComposePayload,
  ComposeRequest,
  Contact,
  ContactInput,
  DraftSaveResult,
  EmailAddress,
  EventInput,
  MailFolder,
  MessageDetail,
  MessageHeader,
  MessageListPage,
  MessageQuery,
  MessageReaction,
  MessageSummary,
  OutgoingAttachment,
  PendingAttachment,
  RecipientSuggestion,
  TaskInput,
  TaskItem,
  TaskList,
  TaskStatus
} from '@shared/types'

const GRAPH_ROOT = 'https://graph.microsoft.com/v1.0'

export class GraphError extends Error {
  readonly status: number
  readonly code: string

  constructor(status: number, code: string, message: string) {
    super(message)
    this.name = 'GraphError'
    this.status = status
    this.code = code
  }
}

type RequestOptions = {
  method?: 'GET' | 'POST' | 'PATCH' | 'DELETE'
  body?: unknown
  headers?: Record<string, string>
}

/**
 * Exchange Online allows four concurrent requests per mailbox per application; going over fails with
 * "Application is over its MailboxConcurrency limit". The slot pool lives at module scope, so every
 * Graph client in the worker shares it and the folder fan-out cannot burst past the limit.
 */
const MAX_CONCURRENT_REQUESTS = 4
const MAX_RETRIES = 4

let inFlight = 0
const waiting: Array<() => void> = []

function acquireSlot(): Promise<void> {
  if (inFlight < MAX_CONCURRENT_REQUESTS) {
    inFlight += 1
    return Promise.resolve()
  }
  return new Promise<void>((resolve) => waiting.push(resolve))
}

function releaseSlot(): void {
  const next = waiting.shift()
  if (next) {
    // Hand the slot straight to the next waiter, keeping inFlight unchanged.
    next()
    return
  }
  inFlight -= 1
}

const sleep = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms))

/** Honours Retry-After when Graph sends one, otherwise backs off exponentially with jitter. */
function retryDelay(response: Response, attempt: number): number {
  const header = response.headers.get('Retry-After')
  if (header) {
    const seconds = Number(header)
    if (Number.isFinite(seconds) && seconds >= 0) return Math.min(seconds * 1000, 15_000)
    const at = Date.parse(header)
    if (!Number.isNaN(at)) return Math.min(Math.max(at - Date.now(), 0), 15_000)
  }
  return Math.min(500 * 2 ** attempt, 8000) + Math.floor(Math.random() * 250)
}

export class Graph {
  private readonly token: () => Promise<string>

  constructor(token: () => Promise<string>) {
    this.token = token
  }

  async request<T = unknown>(pathOrUrl: string, options: RequestOptions = {}): Promise<T> {
    const url = pathOrUrl.startsWith('http') ? pathOrUrl : `${GRAPH_ROOT}${pathOrUrl}`
    const headers: Record<string, string> = {
      Authorization: `Bearer ${await this.token()}`,
      Accept: 'application/json',
      ...options.headers
    }
    let body: string | undefined
    if (options.body !== undefined) {
      headers['Content-Type'] = 'application/json'
      body = JSON.stringify(options.body)
    }
    const method = options.method ?? (body ? 'POST' : 'GET')

    for (let attempt = 0; ; attempt += 1) {
      await acquireSlot()
      let response: Response
      try {
        response = await fetch(url, { method, headers, body })
      } finally {
        releaseSlot()
      }

      // Throttling is normal on a busy mailbox: wait as long as Microsoft asks and try again. A
      // mailbox Exchange is moving to another server also answers 503, but that wait is not
      // measured in seconds, so it is reported straight away instead of retried.
      const retryable = response.status === 429 || response.status === 503 || response.status === 504
      if (retryable && attempt < MAX_RETRIES) {
        if (response.status === 503 && (await isMailboxMoveResponse(response))) {
          // Nothing here can outlast a mailbox move; fall through and describe the error.
        } else {
          await sleep(retryDelay(response, attempt))
          continue
        }
      }

      if (response.status === 204) return undefined as T
      const text = await response.text()
      let json: unknown
      if (text) {
        try {
          json = JSON.parse(text)
        } catch {
          json = undefined
        }
      }
      if (!response.ok) {
        const payload = (json as { error?: { code?: string; message?: string } } | undefined)?.error
        throw new GraphError(
          response.status,
          payload?.code ?? `HTTP_${response.status}`,
          payload?.message ?? text.slice(0, 300) ?? 'Microsoft Graph request failed'
        )
      }
      return json as T
    }
  }
}

export function sameAddress(a: string, b: string): boolean {
  return a.trim().toLowerCase() === b.trim().toLowerCase()
}

/** `/me` for the signed-in user, `/users/{address}` for a shared or delegated mailbox. */
export function mailboxBase(mailbox: string): string {
  return mailbox ? `/users/${encodeURIComponent(mailbox)}` : '/me'
}

/**
 * Exchange parks a mailbox on another server while it is moved, and refuses Graph calls for it: the
 * answer carries "Mailbox move in progress. Try again later.", usually beside "Cross Server access
 * is not allowed for mailbox <guid>". A move takes minutes to hours, so it is not throttling and
 * retrying only makes the user wait before the same error appears.
 */
const MAILBOX_MOVE =
  /mailbox move in progress|cross[- ]server access is not allowed|mailboxintransit/i

const MAILBOX_MOVE_CODES = new Set([
  'ErrorCrossServerAccessDenied',
  'ErrorMailboxMoveInProgress',
  'ErrorMailboxInTransit'
])

function isMailboxMoveInTransit(error: unknown): boolean {
  if (!(error instanceof GraphError)) return false
  return MAILBOX_MOVE_CODES.has(error.code) || MAILBOX_MOVE.test(error.message)
}

/** Peeks at a 503 body without consuming it, since a non-move answer still retries. */
async function isMailboxMoveResponse(response: Response): Promise<boolean> {
  try {
    return MAILBOX_MOVE.test(await response.clone().text())
  } catch {
    return false
  }
}

export function describeGraphError(error: unknown): Error {
  if (error instanceof GraphError) {
    if (isMailboxMoveInTransit(error)) {
      return new Error(
        `Microsoft 365 is moving this mailbox (${error.message}), and Exchange will not send from it while that move is in progress. Courier cannot work around it: wait until the move finishes and send again, or choose a different From address if the account has another mailbox.`
      )
    }
    if (error.status === 429) {
      return new Error(
        `Microsoft 365 is throttling this mailbox because too many requests ran at once. Courier already waited and retried; give it a few seconds and try again. (${error.message})`
      )
    }
    if (error.status === 403) {
      return new Error(
        `Access denied. Your account needs the Microsoft Graph delegated permissions for this mailbox, and Exchange needs to grant you access to it. (${error.message})`
      )
    }
    if (error.status === 404) {
      return new Error(`Not found: the mailbox or item is not reachable with your permissions. (${error.message})`)
    }
    return new Error(error.message)
  }
  if (error instanceof Error) return error
  return new Error(String(error))
}

const enc = encodeURIComponent

function address(raw: unknown): EmailAddress {
  const item = raw as { emailAddress?: { name?: string; address?: string } } | null | undefined
  return { name: item?.emailAddress?.name ?? '', address: item?.emailAddress?.address ?? '' }
}

function addressList(raw: unknown): EmailAddress[] {
  return Array.isArray(raw) ? raw.map(address) : []
}

const FOLDER_SELECT = 'id,displayName,parentFolderId,childFolderCount,unreadItemCount,totalItemCount'

type RawFolder = {
  id: string
  displayName?: string
  parentFolderId?: string
  childFolderCount?: number
  unreadItemCount?: number
  totalItemCount?: number
}

const WELL_KNOWN_ORDER = [
  'inbox',
  'drafts',
  'sentitems',
  'deleteditems',
  'junkemail',
  'archive',
  'outbox',
  'conversationhistory',
  'scheduled'
]

const folderCache = new Map<string, { at: number; folders: MailFolder[] }>()
const FOLDER_CACHE_MS = 5 * 60_000

/**
 * Folder ids in Graph are opaque, so well-known folders are resolved by their alias to keep
 * Inbox/Sent Items/Drafts pinned at the top regardless of the mailbox language.
 */
export async function listFolders(g: Graph, base: string, cacheKey: string, refresh = false): Promise<MailFolder[]> {
  const cached = folderCache.get(cacheKey)
  if (!refresh && cached && Date.now() - cached.at < FOLDER_CACHE_MS) return cached.folders

  const [aliases, roots] = await Promise.all([
    Promise.allSettled(
      WELL_KNOWN_ORDER.map((name) =>
        g.request<RawFolder>(`${base}/mailFolders/${name}?$select=${FOLDER_SELECT}`)
      )
    ),
    g.request<{ value: RawFolder[] }>(`${base}/mailFolders?$top=100&$select=${FOLDER_SELECT}`)
  ])

  const wellKnownByid = new Map<string, { name: string; order: number }>()
  aliases.forEach((result, index) => {
    if (result.status === 'fulfilled' && result.value?.id) {
      wellKnownByid.set(result.value.id, { name: WELL_KNOWN_ORDER[index]!, order: index })
    }
  })

  const collected = new Map<string, RawFolder>()
  for (const folder of roots.value ?? []) collected.set(folder.id, folder)

  const rootsNeedingChildren = (roots.value ?? []).filter((folder) => (folder.childFolderCount ?? 0) > 0)
  const childResults = await Promise.allSettled(
    rootsNeedingChildren.map((folder) =>
      g.request<{ value: RawFolder[] }>(
        `${base}/mailFolders/${enc(folder.id)}/childFolders?$top=100&$select=${FOLDER_SELECT}`
      )
    )
  )
  for (const result of childResults) {
    if (result.status !== 'fulfilled') continue
    for (const folder of result.value.value ?? []) collected.set(folder.id, folder)
  }

  const all = [...collected.values()]
  const known = new Set(all.map((folder) => folder.id))
  const rank = (folder: RawFolder): number => wellKnownByid.get(folder.id)?.order ?? WELL_KNOWN_ORDER.length

  const sortFolders = (a: RawFolder, b: RawFolder): number => {
    const diff = rank(a) - rank(b)
    if (diff !== 0) return diff
    return (a.displayName ?? '').localeCompare(b.displayName ?? '')
  }

  const childrenOf = (id: string): RawFolder[] => all.filter((folder) => folder.parentFolderId === id).sort(sortFolders)
  const rootsList = all
    .filter((folder) => !folder.parentFolderId || !known.has(folder.parentFolderId))
    .sort(sortFolders)

  const out: MailFolder[] = []
  const seen = new Set<string>()
  const walk = (folder: RawFolder, depth: number): void => {
    if (seen.has(folder.id) || depth > 2) return
    seen.add(folder.id)
    const meta = wellKnownByid.get(folder.id)
    out.push({
      id: folder.id,
      displayName: folder.displayName ?? '(unnamed folder)',
      parentFolderId: folder.parentFolderId ?? null,
      childFolderCount: folder.childFolderCount ?? 0,
      unreadItemCount: folder.unreadItemCount ?? 0,
      totalItemCount: folder.totalItemCount ?? 0,
      depth,
      wellKnown: meta?.name ?? null
    })
    for (const child of childrenOf(folder.id)) walk(child, depth + 1)
  }
  for (const folder of rootsList) walk(folder, 0)

  folderCache.set(cacheKey, { at: Date.now(), folders: out })
  return out
}

export function invalidateFolders(cacheKey: string): void {
  folderCache.delete(cacheKey)
}

const MESSAGE_SELECT =
  'id,subject,from,toRecipients,receivedDateTime,isRead,hasAttachments,importance,bodyPreview,flag,webLink,categories,conversationId'

type RawExtendedProperty = {
  id?: string
  value?: unknown
}

type RawMessage = {
  id: string
  subject?: string
  from?: unknown
  toRecipients?: unknown
  ccRecipients?: unknown
  bccRecipients?: unknown
  receivedDateTime?: string
  sentDateTime?: string
  isRead?: boolean
  hasAttachments?: boolean
  importance?: string
  bodyPreview?: string
  body?: { contentType?: string; content?: string }
  flag?: { flagStatus?: string }
  webLink?: string
  conversationId?: string
  parentFolderId?: string
  internetMessageId?: string
  isDraft?: boolean
  categories?: string[]
  attachments?: RawAttachment[]
  singleValueExtendedProperties?: RawExtendedProperty[]
}

type RawAttachment = {
  id: string
  name?: string
  contentType?: string
  size?: number
  isInline?: boolean
}

function toSummary(raw: RawMessage): MessageSummary {
  const importance = raw.importance
  return {
    id: raw.id,
    subject: raw.subject?.trim() ? raw.subject : '(no subject)',
    from: address(raw.from),
    toRecipients: addressList(raw.toRecipients),
    receivedDateTime: raw.receivedDateTime ?? new Date().toISOString(),
    isRead: raw.isRead ?? true,
    hasAttachments: raw.hasAttachments ?? false,
    importance: importance === 'low' || importance === 'high' ? importance : 'normal',
    bodyPreview: raw.bodyPreview ?? '',
    flagged: raw.flag?.flagStatus === 'flagged',
    webLink: raw.webLink ?? '',
    conversationId: raw.conversationId ?? '',
    parentFolderId: raw.parentFolderId ?? '',
    categories: (raw.categories ?? []).filter((name) => typeof name === 'string' && name.trim())
  }
}

/**
 * Replaces the categories on a message. Names are plain strings in Graph, so a name not yet in the
 * mailbox's master list still applies to the message.
 */
export async function setMessageCategories(
  g: Graph,
  base: string,
  messageId: string,
  categories: string[]
): Promise<string[]> {
  await g.request(`${base}/messages/${enc(messageId)}`, { method: 'PATCH', body: { categories } })
  return categories
}

/**
 * The mailbox's master category list, used to suggest names. Reading it needs MailboxSettings.ReadWrite,
 * which a session signed in before this feature may not have, so a failure degrades to suggestions
 * from the message itself rather than surfacing an error.
 */
export async function listMasterCategories(g: Graph, base: string): Promise<CategoryInfo[]> {
  try {
    const page = await g.request<{ value?: Array<{ displayName?: string; color?: string }> }>(
      `${base}/outlook/masterCategories?$top=200`
    )
    return (page.value ?? [])
      .map((item) => ({ displayName: (item.displayName ?? '').trim(), color: item.color ?? 'preset0' }))
      .filter((item) => item.displayName)
      .sort((a, b) => a.displayName.localeCompare(b.displayName))
  } catch {
    return []
  }
}

/** Folder display names looked up for search hits, which can come from any folder in the mailbox. */
const folderNameCache = new Map<string, { at: number; name: string }>()

async function folderNameFor(g: Graph, base: string, folderId: string): Promise<string> {
  const key = `${base}|${folderId}`
  const cached = folderNameCache.get(key)
  if (cached && Date.now() - cached.at < FOLDER_CACHE_MS) return cached.name
  let name = ''
  try {
    const folder = await g.request<{ displayName?: string }>(
      `${base}/mailFolders/${enc(folderId)}?$select=displayName`
    )
    name = folder.displayName ?? ''
  } catch {
    // A folder removed between the search and this lookup simply gets no label.
  }
  folderNameCache.set(key, { at: Date.now(), name })
  return name
}

/** Names the folder each mailbox-wide search hit came from, one lookup per distinct folder. */
async function nameSourceFolders(
  g: Graph,
  base: string,
  items: MessageSummary[]
): Promise<MessageSummary[]> {
  const ids = [...new Set(items.map((item) => item.parentFolderId).filter(Boolean))]
  if (!ids.length) return items
  const names = new Map<string, string>()
  await Promise.all(
    ids.slice(0, 20).map(async (id) => {
      names.set(id, await folderNameFor(g, base, id))
    })
  )
  return items.map((item) => ({ ...item, parentFolderName: names.get(item.parentFolderId) ?? '' }))
}

/**
 * The KQL expression behind a list query: the advanced fields first, then whatever was typed in the
 * search box. `$search` is the only message query that carries keywords and date or attachment
 * restrictions at once, so both halves are terms joined with AND.
 */
function searchTerm(query: MessageQuery): string {
  const advanced: AdvancedSearch | undefined = query.advanced
  const terms: string[] = []
  if (advanced) {
    const field = (name: string, value: string | undefined): void => {
      // A quote would end the term early; KQL reads the cleaned value as one term.
      const clean = (value ?? '').replace(/"/g, '').replace(/\s+/g, ' ').trim()
      if (clean) terms.push(`${name}:"${clean}"`)
    }
    field('from', advanced.from)
    field('to', advanced.to)
    field('subject', advanced.subject)
    field('body', advanced.body)
    const after = advanced.receivedAfter.trim()
    const before = advanced.receivedBefore.trim()
    const isDate = (value: string) => /^\d{4}-\d{2}-\d{2}$/.test(value)
    if (isDate(after) && isDate(before) && after > before) {
      throw new Error('The “Received after” date is later than “Received before”.')
    }
    if (isDate(after)) terms.push(`received>=${after}`)
    // A date bound covers that whole day, so a “before” of the 29th still finds the 29th's mail.
    if (isDate(before)) terms.push(`received<=${before}`)
    if (advanced.hasAttachments) terms.push('hasAttachments:true')
  }
  const typed = query.search?.replace(/"/g, '').trim()
  if (typed) terms.push(typed)
  return terms.join(' AND ')
}

export async function listMessages(
  g: Graph,
  base: string,
  query: MessageQuery
): Promise<MessageListPage> {
  const term = searchTerm(query)
  const search = Boolean(term)

  if (query.nextLink) {
    const page = await g.request<{ value: RawMessage[]; '@odata.nextLink'?: string }>(query.nextLink)
    const items = (page.value ?? []).map(toSummary)
    return {
      items: search ? await nameSourceFolders(g, base, items) : items,
      nextLink: page['@odata.nextLink'] ?? null
    }
  }

  const params = new URLSearchParams()
  params.set('$top', String(query.top ?? 50))
  // Search runs across the whole mailbox, so hits have to carry their folder; a folder browse
  // already knows it and saves the field.
  params.set('$select', search ? `${MESSAGE_SELECT},parentFolderId` : MESSAGE_SELECT)
  if (search) {
    // Graph rejects $orderby together with $search, and the whole expression sits inside the quotes
    // with the quotes of its own KQL terms escaped.
    params.set('$search', `"${term.replace(/"/g, '\\"')}"`)
  } else {
    params.set('$orderby', 'receivedDateTime desc')
  }

  const path = query.folderId
    ? `${base}/mailFolders/${enc(query.folderId)}/messages?${params.toString()}`
    : `${base}/messages?${params.toString()}`
  const page = await g.request<{ value: RawMessage[]; '@odata.nextLink'?: string }>(path)
  const items = (page.value ?? []).map(toSummary)
  return {
    items: search ? await nameSourceFolders(g, base, items) : items,
    nextLink: page['@odata.nextLink'] ?? null
  }
}

/**
 * An HTML body refers to an embedded picture as `src="cid:<contentId>"`, which only Outlook can
 * resolve. Courier has to fetch the attachment's bytes and inline them. Bounds keep a huge inline
 * image, or a message with dozens of them, from stalling the reading pane; anything past them keeps
 * its cid: reference and shows as broken, as it did before.
 */
const INLINE_IMAGE_MAX_BYTES = 4 * 1024 * 1024
const INLINE_IMAGE_TOTAL_BYTES = 10 * 1024 * 1024
const INLINE_IMAGE_MAX_FETCHES = 12

function contentIdKey(value: string): string {
  return value.trim().replace(/^<|>$/g, '').toLowerCase()
}

/** The content ids an HTML body points at, normalised the way attachments report them. */
function referencedContentIds(html: string): Set<string> {
  const ids = new Set<string>()
  const pattern = /cid:([^"'\s)>]+)/gi
  let match: RegExpExecArray | null
  while ((match = pattern.exec(html))) {
    const raw = match[1]
    if (!raw) continue
    try {
      ids.add(contentIdKey(decodeURIComponent(raw)))
    } catch {
      ids.add(contentIdKey(raw))
    }
  }
  return ids
}

function replaceCidImages(html: string, images: Map<string, string>): string {
  if (!images.size) return html
  return html.replace(/cid:([^"'\s)>]+)/gi, (match, raw: string) => {
    let decoded = raw
    try {
      decoded = decodeURIComponent(raw)
    } catch {
      // Keep the raw form when the cid is not valid percent-encoding.
    }
    return images.get(contentIdKey(decoded)) ?? match
  })
}

/**
 * Resolves the cid: pictures in a message body to data URLs. `contentId` cannot be asked for in the
 * attachments expand select (Graph rejects it on the base attachment type), so candidates are read
 * one at a time; those reads do return contentId and contentBytes.
 */
async function inlineImages(
  g: Graph,
  base: string,
  messageId: string,
  html: string,
  attachments: RawAttachment[]
): Promise<string> {
  const wanted = referencedContentIds(html)
  if (!wanted.size) return html

  const candidates = [...attachments]
    .filter((item) => item.isInline || /^image\//i.test(item.contentType ?? ''))
    .sort((a, b) => Number(b.isInline ?? false) - Number(a.isInline ?? false))

  const images = new Map<string, string>()
  let budget = INLINE_IMAGE_TOTAL_BYTES
  let fetches = 0
  for (const attachment of candidates) {
    if (images.size >= wanted.size || fetches >= INLINE_IMAGE_MAX_FETCHES) break
    const size = attachment.size ?? 0
    if (size > INLINE_IMAGE_MAX_BYTES || size > budget) continue
    fetches += 1
    try {
      const raw = await g.request<{
        contentId?: string
        contentBytes?: string
        contentType?: string
      }>(`${base}/messages/${enc(messageId)}/attachments/${enc(attachment.id)}`)
      const contentId = raw.contentId?.trim()
      if (!contentId || !raw.contentBytes) continue
      const key = contentIdKey(contentId)
      if (!wanted.has(key) || images.has(key)) continue
      budget -= size
      images.set(
        key,
        `data:${raw.contentType || attachment.contentType || 'application/octet-stream'};base64,${raw.contentBytes}`
      )
    } catch {
      // One unreadable attachment should not take the whole message down with it.
    }
  }
  return replaceCidImages(html, images)
}

/**
 * Outlook reactions are not part of the message resource: Exchange keeps them in MAPI extended
 * properties under this set, and Graph can only hand over the raw values. The reaction blob is a
 * JSON document ({ Version, Reactions: [{ Name, Email, Type, DateTime }] }); OwnerReactionType is
 * this mailbox's own reaction, as a name rather than an emoji.
 */
const REACTION_PROPERTY_SET = '41F28F13-83F4-4114-A584-EEDB5A6B0BFF'
const REACTION_BLOB_ID = `Binary ${REACTION_PROPERTY_SET} name MapiReactionsBlob`
const OWNER_REACTION_ID = `String ${REACTION_PROPERTY_SET} name OwnerReactionType`

const REACTION_EXPAND = `singleValueExtendedProperties($filter=${encodeURIComponent(
  `id eq '${REACTION_BLOB_ID}' or id eq '${OWNER_REACTION_ID}'`
)})`

const REACTION_EMOJI: Record<string, string> = {
  like: '👍',
  heart: '❤️',
  celebrate: '🎉',
  laugh: '😆',
  surprised: '😲',
  sad: '😢'
}

function reactionEmoji(type: string): string {
  return REACTION_EMOJI[type.trim().toLowerCase()] ?? '🙂'
}

/** A Binary extended property comes back base64; its bytes are the UTF-8 JSON document. */
function decodeBase64Json(value: unknown): unknown {
  if (typeof value !== 'string' || !value) return undefined
  try {
    const binary = atob(value)
    const bytes = Uint8Array.from(binary, (char) => char.charCodeAt(0))
    return JSON.parse(new TextDecoder().decode(bytes))
  } catch {
    return undefined
  }
}

type RawReaction = { Name?: string; Email?: string; Type?: string; DateTime?: string }

function readReactions(properties: RawExtendedProperty[] | undefined): {
  reactions: MessageReaction[]
  myReaction: string
} {
  const valueOf = (id: string): unknown =>
    (properties ?? []).find((property) => property.id === id)?.value

  const blob = decodeBase64Json(valueOf(REACTION_BLOB_ID))
  const list = Array.isArray(blob)
    ? blob
    : (blob as { Reactions?: unknown } | null | undefined)?.Reactions
  const reactions: MessageReaction[] = (Array.isArray(list) ? list : [])
    .map((item) => item as RawReaction)
    .filter((item) => typeof item?.Type === 'string' && !!item.Type.trim())
    .map((item) => ({
      type: item.Type!.trim(),
      emoji: reactionEmoji(item.Type!),
      name: (item.Name ?? '').trim(),
      address: (item.Email ?? '').trim(),
      at: item.DateTime ?? ''
    }))

  const mine = valueOf(OWNER_REACTION_ID)
  const myReaction = typeof mine === 'string' && mine.trim() ? reactionEmoji(mine) : ''
  return { reactions, myReaction }
}

export async function getMessage(g: Graph, base: string, id: string): Promise<MessageDetail> {
  const select = `${MESSAGE_SELECT},ccRecipients,bccRecipients,sentDateTime,body,internetMessageId`
  const attachments = 'attachments($select=id,name,contentType,size,isInline)'
  let raw: RawMessage
  try {
    raw = await g.request<RawMessage>(`${base}/messages/${enc(id)}?$select=${select}&$expand=${attachments},${REACTION_EXPAND}`)
  } catch (error) {
    // The reaction properties are unmodelled Exchange data: a mailbox that refuses the expand still
    // gets to read the message, just without its reactions.
    if (!(error instanceof GraphError) || error.status !== 400) throw error
    raw = await g.request<RawMessage>(`${base}/messages/${enc(id)}?$select=${select}&$expand=${attachments}`)
  }
  const bodyHtml = raw.body?.content ?? ''
  const { reactions, myReaction } = readReactions(raw.singleValueExtendedProperties)
  return {
    ...toSummary(raw),
    ccRecipients: addressList(raw.ccRecipients),
    bccRecipients: addressList(raw.bccRecipients),
    sentDateTime: raw.sentDateTime ?? null,
    bodyHtml: await inlineImages(g, base, id, bodyHtml, raw.attachments ?? []),
    conversationId: raw.conversationId ?? '',
    internetMessageId: raw.internetMessageId ?? '',
    attachments: (raw.attachments ?? []).map((item) => ({
      id: item.id,
      name: item.name ?? 'attachment',
      contentType: item.contentType ?? 'application/octet-stream',
      size: item.size ?? 0,
      isInline: item.isInline ?? false
    })),
    reactions,
    myReaction
  }
}

/**
 * The internet headers Exchange kept for a message: what the message arrived with, as a mail
 * client's "view source" shows them. Graph only exposes them on a single message, and only the
 * subset Exchange stores, so they are fetched on demand rather than with every open message.
 */
export async function getMessageHeaders(
  g: Graph,
  base: string,
  id: string
): Promise<MessageHeader[]> {
  const raw = await g.request<{
    internetMessageHeaders?: Array<{ name?: string; value?: string }>
  }>(`${base}/messages/${enc(id)}?$select=internetMessageHeaders`)
  return (raw.internetMessageHeaders ?? [])
    .filter((header) => !!header.name)
    .map((header) => ({ name: header.name!, value: header.value ?? '' }))
}

/**
 * Every message Exchange groups under one conversationId, oldest first. Drafts are left out so an
 * unsent reply does not look like a reply, and the newest 50 keep a long thread to one round trip.
 */
export async function listThread(
  g: Graph,
  base: string,
  conversationId: string
): Promise<MessageSummary[]> {
  const id = conversationId.trim()
  if (!id) return []
  const params = (ordered: boolean): string => {
    const search = new URLSearchParams({
      $select: `${MESSAGE_SELECT},sentDateTime`,
      $filter: `conversationId eq '${id.replace(/'/g, "''")}'`,
      $top: '100'
    })
    if (ordered) search.set('$orderby', 'receivedDateTime desc')
    return `${base}/messages?${search.toString()}`
  }

  let page: { value?: RawMessage[] }
  try {
    page = await g.request(params(true))
  } catch (error) {
    // Exchange rejects some $filter/$orderby combinations outright with InefficientFilter.
    if (!(error instanceof GraphError) || error.code !== 'InefficientFilter') throw error
    page = await g.request(params(false))
  }

  return (page.value ?? [])
    .filter((raw) => !raw.isDraft)
    .sort((a, b) => (a.receivedDateTime ?? '').localeCompare(b.receivedDateTime ?? ''))
    .slice(-50)
    .map(toSummary)
}

export async function setRead(g: Graph, base: string, id: string, isRead: boolean): Promise<void> {
  await g.request(`${base}/messages/${enc(id)}`, { method: 'PATCH', body: { isRead } })
}

export async function setFlagged(g: Graph, base: string, id: string, flagged: boolean): Promise<void> {
  await g.request(`${base}/messages/${enc(id)}`, {
    method: 'PATCH',
    body: { flag: { flagStatus: flagged ? 'flagged' : 'notFlagged' } }
  })
}

export async function moveMessage(g: Graph, base: string, id: string, destinationId: string): Promise<void> {
  await g.request(`${base}/messages/${enc(id)}/move`, { method: 'POST', body: { destinationId } })
}

export async function deleteMessage(g: Graph, base: string, id: string): Promise<void> {
  await moveMessage(g, base, id, 'deleteditems')
}

export async function getAttachment(
  g: Graph,
  base: string,
  messageId: string,
  attachmentId: string
): Promise<{ name: string; contentType: string; contentBytes: string }> {
  const raw = await g.request<{ name?: string; contentType?: string; contentBytes?: string }>(
    `${base}/messages/${enc(messageId)}/attachments/${enc(attachmentId)}`
  )
  return {
    name: raw.name ?? 'attachment',
    contentType: raw.contentType ?? 'application/octet-stream',
    contentBytes: raw.contentBytes ?? ''
  }
}

type RawContact = {
  id: string
  displayName?: string
  emailAddresses?: Array<{ name?: string; address?: string }>
  companyName?: string
  jobTitle?: string
  mobilePhone?: string
  businessPhones?: string[]
}

const CONTACT_SELECT = 'id,displayName,emailAddresses,companyName,jobTitle,mobilePhone,businessPhones'

function toContact(raw: RawContact): Contact {
  return {
    id: raw.id,
    displayName: raw.displayName ?? '',
    emailAddresses: (raw.emailAddresses ?? [])
      .filter((entry) => !!entry.address)
      .map((entry) => ({ name: entry.name ?? '', address: entry.address! })),
    companyName: raw.companyName ?? '',
    jobTitle: raw.jobTitle ?? '',
    mobilePhone: raw.mobilePhone ?? '',
    businessPhones: raw.businessPhones ?? []
  }
}

/** Writes only the fields the contact form owns; everything else on the item is left alone. */
function contactBody(input: ContactInput): Record<string, unknown> {
  return {
    displayName: input.displayName,
    emailAddresses: input.emailAddresses.map((item) => ({
      address: item.address,
      name: item.name || input.displayName
    })),
    companyName: input.companyName,
    jobTitle: input.jobTitle,
    mobilePhone: input.mobilePhone,
    businessPhones: input.businessPhones
  }
}

export async function listContacts(g: Graph, base: string): Promise<Contact[]> {
  const page = await g.request<{ value: RawContact[] }>(
    `${base}/contacts?$top=200&$select=${CONTACT_SELECT}&$orderby=displayName`
  )
  return (page.value ?? []).map(toContact)
}

/** How many recent sent items feed the recipient list, and how long the result is reused. */
const SENT_RECIPIENT_SAMPLE = 200
const RECIPIENT_CACHE_MS = 5 * 60_000
// Keyed by account and mailbox, not by Graph path: every account's own mailbox is `/me`, so a
// base-only key would hand one account the other's contacts.
const recipientCache = new Map<string, { at: number; items: RecipientSuggestion[] }>()

export function invalidateRecipientSuggestions(cacheKey: string): void {
  recipientCache.delete(cacheKey)
}

type ScoredAddress = { name: string; address: string; score: number }

/** Addresses seen in this mailbox's Sent Items, counted so frequent correspondents rank first. */
async function sentRecipients(g: Graph, base: string): Promise<Map<string, ScoredAddress>> {
  const counts = new Map<string, ScoredAddress>()
  try {
    const page = await g.request<{ value: Array<{ toRecipients?: unknown; ccRecipients?: unknown }> }>(
      `${base}/mailFolders/sentitems/messages?$select=toRecipients,ccRecipients&$top=${SENT_RECIPIENT_SAMPLE}`
    )
    for (const message of page.value ?? []) {
      const list = [...addressList(message.toRecipients), ...addressList(message.ccRecipients)]
      for (const recipient of list) {
        const address = recipient.address.trim()
        if (!address.includes('@')) continue
        const key = address.toLowerCase()
        const existing = counts.get(key)
        if (existing) existing.score += 1
        else counts.set(key, { name: recipient.name.trim(), address, score: 1 })
      }
    }
  } catch {
    // Without Sent Items the contacts below still make a usable list.
  }
  return counts
}

/**
 * To/Cc autocomplete: personal contacts plus everyone this mailbox has written to. Both come from
 * data Courier can already read, so no extra consent is involved; one cache entry per mailbox
 * keeps opening a composer from asking Graph again.
 */
export async function listRecipientSuggestions(
  g: Graph,
  base: string,
  cacheKey: string
): Promise<RecipientSuggestion[]> {
  const cached = recipientCache.get(cacheKey)
  if (cached && Date.now() - cached.at < RECIPIENT_CACHE_MS) return cached.items

  const [contacts, sent] = await Promise.allSettled([listContacts(g, base), sentRecipients(g, base)])
  const merged: Map<string, ScoredAddress> = sent.status === 'fulfilled' ? sent.value : new Map()

  if (contacts.status === 'fulfilled') {
    for (const contact of contacts.value) {
      const name = contact.displayName.trim()
      for (const email of contact.emailAddresses) {
        const address = email.address.trim()
        if (!address) continue
        const key = address.toLowerCase()
        const existing = merged.get(key)
        if (existing) {
          // A curated contact name beats the one an old message happened to carry.
          if (name) existing.name = name
        } else {
          merged.set(key, { name: name || email.name.trim(), address, score: 0 })
        }
      }
    }
  }

  const items: RecipientSuggestion[] = [...merged.values()]
    .sort((a, b) => b.score - a.score || (a.name || a.address).localeCompare(b.name || b.address))
    .map((item) => ({ name: item.name || item.address, address: item.address }))

  recipientCache.set(cacheKey, { at: Date.now(), items })
  return items
}

export async function createContact(g: Graph, base: string, input: ContactInput): Promise<Contact> {
  const raw = await g.request<RawContact>(`${base}/contacts`, { method: 'POST', body: contactBody(input) })
  return toContact(raw)
}

export async function updateContact(
  g: Graph,
  base: string,
  id: string,
  input: ContactInput
): Promise<Contact> {
  const raw = await g.request<RawContact | undefined>(`${base}/contacts/${enc(id)}`, {
    method: 'PATCH',
    body: contactBody(input)
  })
  // Graph normally returns the updated item, but a 204 would leave us with nothing to map.
  if (!raw) return { id, ...input }
  return toContact({ ...raw, id: raw.id ?? id })
}

export async function deleteContact(g: Graph, base: string, id: string): Promise<void> {
  await g.request(`${base}/contacts/${enc(id)}`, { method: 'DELETE' })
}

type RawTaskList = {
  id: string
  displayName?: string
  wellknownListName?: string
}

/**
 * Microsoft To Do lists. They belong to the signed-in user rather than to a mailbox, so these calls
 * always run against /me; there are no shared-mailbox To Do lists.
 */
export async function listTaskLists(g: Graph): Promise<TaskList[]> {
  // To Do rejects $select with "Invalid request" (RequestBroker--ParseUri), so no projection here.
  const page = await g.request<{ value?: RawTaskList[] }>('/me/todo/lists?$top=100')
  return (page.value ?? [])
    .map((list) => ({
      id: list.id,
      displayName: (list.displayName ?? '').trim() || 'Tasks',
      wellKnown: list.wellknownListName ?? null
    }))
    .sort((a, b) => {
      // The default "Tasks" list opens first; the rest are alphabetical.
      const rank = (list: TaskList) => (list.wellKnown === 'defaultList' ? 0 : 1)
      return rank(a) - rank(b) || a.displayName.localeCompare(b.displayName)
    })
}

type RawTask = {
  id: string
  title?: string
  status?: string
  importance?: string
  dueDateTime?: { dateTime?: string; timeZone?: string }
  body?: { content?: string; contentType?: string }
}

const TASK_STATUSES = new Set<TaskStatus>([
  'notStarted',
  'inProgress',
  'completed',
  'waitingOnOthers',
  'deferred'
])

/** To Do dates are local calendar days; keep only the date part so no timezone shifts it. */
function taskDueDate(value: { dateTime?: string } | undefined): string {
  const dateTime = value?.dateTime ?? ''
  return /^\d{4}-\d{2}-\d{2}/.test(dateTime) ? dateTime.slice(0, 10) : ''
}

function toTask(raw: RawTask, listId: string): TaskItem {
  const status = raw.status as TaskStatus | undefined
  const importance = raw.importance
  return {
    id: raw.id,
    listId,
    title: raw.title?.trim() ? raw.title : '(untitled task)',
    status: status && TASK_STATUSES.has(status) ? status : 'notStarted',
    importance: importance === 'low' || importance === 'high' ? importance : 'normal',
    due: taskDueDate(raw.dueDateTime),
    notes: raw.body?.content ?? ''
  }
}

/** Open tasks by due date (undated last), completed ones at the end. */
function sortTasks(items: TaskItem[]): TaskItem[] {
  const rank = (task: TaskItem) => (task.status === 'completed' ? 1 : 0)
  return [...items].sort((a, b) => {
    const byStatus = rank(a) - rank(b)
    if (byStatus) return byStatus
    if (a.due !== b.due) {
      if (!a.due) return 1
      if (!b.due) return -1
      return a.due.localeCompare(b.due)
    }
    return a.title.localeCompare(b.title)
  })
}

export async function listTasks(g: Graph, listId: string): Promise<TaskItem[]> {
  // $select is unsupported on To Do resources too: asking for fields fails the whole request.
  const page = await g.request<{ value?: RawTask[] }>(
    `/me/todo/lists/${enc(listId)}/tasks?$top=100`
  )
  return sortTasks((page.value ?? []).map((task) => toTask(task, listId)))
}

/** A null due date is how Graph clears one: leaving the property out would keep the old date. */
function taskBody(input: TaskInput): Record<string, unknown> {
  return {
    title: input.title,
    importance: input.importance,
    body: { content: input.notes, contentType: 'text' },
    dueDateTime: input.due ? { dateTime: `${input.due}T00:00:00.0000000`, timeZone: 'UTC' } : null
  }
}

function taskPath(listId: string, taskId?: string): string {
  const path = `/me/todo/lists/${enc(listId)}/tasks`
  return taskId ? `${path}/${enc(taskId)}` : path
}

export async function createTask(g: Graph, listId: string, input: TaskInput): Promise<TaskItem> {
  const raw = await g.request<RawTask>(taskPath(listId), { method: 'POST', body: taskBody(input) })
  return toTask(raw, listId)
}

export async function updateTask(
  g: Graph,
  listId: string,
  taskId: string,
  input: TaskInput
): Promise<TaskItem> {
  const raw = await g.request<RawTask>(taskPath(listId, taskId), {
    method: 'PATCH',
    body: taskBody(input)
  })
  return toTask(raw, listId)
}

export async function setTaskStatus(
  g: Graph,
  listId: string,
  taskId: string,
  completed: boolean
): Promise<TaskItem> {
  const raw = await g.request<RawTask>(taskPath(listId, taskId), {
    method: 'PATCH',
    body: { status: completed ? 'completed' : 'notStarted' }
  })
  return toTask(raw, listId)
}

export async function deleteTask(g: Graph, listId: string, taskId: string): Promise<void> {
  await g.request(taskPath(listId, taskId), { method: 'DELETE' })
}

type RawPostalAddress = {
  street?: string
  /** Suburb or town, as Graph names the field. */
  city?: string
  state?: string
  postalCode?: string
  countryOrRegion?: string
}

type RawCoordinates = {
  latitude?: number
  longitude?: number
}

type RawLocation = {
  displayName?: string
  address?: RawPostalAddress
  coordinates?: RawCoordinates
}

type RawEvent = {
  id: string
  subject?: string
  start?: { dateTime?: string; timeZone?: string }
  end?: { dateTime?: string; timeZone?: string }
  isAllDay?: boolean
  location?: RawLocation
  locations?: RawLocation[]
  organizer?: { emailAddress?: { name?: string; address?: string } }
  showAs?: string
  isOnlineMeeting?: boolean
  webLink?: string
  bodyPreview?: string
  body?: { contentType?: string; content?: string }
  attendees?: Array<{
    emailAddress?: { name?: string; address?: string }
    type?: string
    status?: { response?: string }
  }>
}

function graphDateTime(value: { dateTime?: string; timeZone?: string } | undefined): string {
  const dateTime = value?.dateTime
  if (!dateTime) return new Date().toISOString()
  // Calendar reads request `Prefer: outlook.timezone="UTC"`, so the value is naive UTC.
  if (/[zZ]$|[+-]\d{2}:\d{2}$/.test(dateTime)) return dateTime
  return `${dateTime}Z`
}

/**
 * Outlook and Microsoft Bookings invitations keep the street address in the location's structured
 * `address`, often with only a room or business name as the display name. Write it out the way a
 * postal address reads: street, suburb, state and postcode, then country.
 */
function postalAddress(address: RawPostalAddress | undefined): string {
  if (!address) return ''
  const clean = (value: string | undefined) => value?.trim() ?? ''
  const locality = [clean(address.street), clean(address.city)].filter(Boolean).join(', ')
  const region = [clean(address.state), clean(address.postalCode)].filter(Boolean).join(' ')
  return [locality, region, clean(address.countryOrRegion)].filter(Boolean).join(', ')
}

/** The event body as plain text, so an address label or table can be read without its markup. */
function bodyText(body: RawEvent['body']): string {
  const content = body?.content ?? ''
  if (!content) return ''
  if ((body?.contentType ?? '').toLowerCase() === 'text') return content
  return content
    .replace(/<(script|style)[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|div|tr|td|th|li|h[1-6])>/gi, '\n')
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#(?:39|x27);|&apos;/gi, "'")
}

/** Labels booking systems put beside a postal address in the notes. */
const ADDRESS_LABEL =
  /^(?:address|site|site address|job address|service address|customer address|location)\s*[:\-–]\s*(.+)$/i

/**
 * A street address line that ends in a suburb and postal code — "12 Thomas St, Sorell TAS 7172" or
 * "123 Main St, Redmond, WA 98052". It has to start at the street number so totals, dates and
 * phone numbers elsewhere in the notes are not mistaken for an address.
 */
const POSTAL_LINE =
  /^(?:(?:unit|level|shop|suite|apt|apartment|lot)\s+[\w/-]+\s*,?\s*)?\d{1,6}[A-Za-z]?\s+[A-Za-z][\w'’.\-]*(?:\s+[\w'’.\-]+){0,5}\s*,\s*[^,]{1,40}(?:,\s*[^,]{1,40})?\s*,?\s*(?:[A-Z]{2,3}\s+)?\d{4,6}\b/i

/**
 * Booking systems often leave only the street in the location field and keep the full postal
 * address in the event's notes. Find an address there, preferring one behind an explicit label.
 */
function addressFromNotes(text: string): string {
  if (!text) return ''
  const lines = text
    .split(/\r?\n/)
    .map((line) => line.replace(/[ \t\u00a0]+/g, ' ').trim())
    .filter(Boolean)
  for (let index = 0; index < lines.length; index += 1) {
    const line = lines[index]!
    const labelled = ADDRESS_LABEL.exec(line)?.[1]?.trim()
    if (!labelled) continue
    const value = labelled.split(/\s+(?:phone|mobile|email|e-mail)\b\s*[:\-]/i)[0]?.trim() ?? ''
    if (value.length <= 160 && POSTAL_LINE.test(value)) return value
    // A table can put the label and its value on separate lines, or split the street from the suburb.
    const together = [value, lines[index + 1]].filter(Boolean).join(', ')
    if (together.length <= 160 && POSTAL_LINE.test(together)) return together
  }
  return lines.find((line) => line.length <= 160 && POSTAL_LINE.test(line)) ?? ''
}

function toEvent(raw: RawEvent): CalendarEvent {
  const attendees: Attendee[] = (raw.attendees ?? []).map((item) => ({
    name: item.emailAddress?.name ?? '',
    address: item.emailAddress?.address ?? '',
    type: item.type ?? 'required',
    response: item.status?.response ?? 'none'
  }))
  // `location` and `locations` mirror each other, but only one of them always carries the
  // coordinates — an event with a typed street can still have a map point from Bing Autosuggest.
  const coordinates = [raw.location?.coordinates, raw.locations?.[0]?.coordinates].find(
    (item): item is { latitude: number; longitude: number } =>
      typeof item?.latitude === 'number' && typeof item?.longitude === 'number'
  )
  return {
    id: raw.id,
    subject: raw.subject?.trim() ? raw.subject : '(no subject)',
    start: graphDateTime(raw.start),
    end: graphDateTime(raw.end),
    isAllDay: raw.isAllDay ?? false,
    location: raw.location?.displayName || raw.locations?.[0]?.displayName || '',
    locationAddress:
      postalAddress(raw.location?.address) ||
      postalAddress(raw.locations?.[0]?.address) ||
      addressFromNotes(bodyText(raw.body) || raw.bodyPreview || ''),
    locationPoint: coordinates
      ? { latitude: coordinates.latitude, longitude: coordinates.longitude }
      : null,
    organizer: raw.organizer?.emailAddress?.name || raw.organizer?.emailAddress?.address || '',
    showAs: raw.showAs ?? 'busy',
    isOnlineMeeting: raw.isOnlineMeeting ?? false,
    webLink: raw.webLink ?? '',
    attendees,
    bodyPreview: raw.bodyPreview ?? ''
  }
}

export async function listEvents(
  g: Graph,
  base: string,
  start: string,
  end: string,
  calendarId?: string,
  calendarKey?: string
): Promise<CalendarEvent[]> {
  const params = new URLSearchParams({
    startDateTime: start,
    endDateTime: end,
    $select:
      'id,subject,start,end,isAllDay,location,locations,organizer,showAs,isOnlineMeeting,webLink,bodyPreview,body,attendees',
    $orderby: 'start/dateTime',
    $top: '200'
  })
  const path = calendarId
    ? `${base}/calendars/${enc(calendarId)}/calendarView?${params.toString()}`
    : `${base}/calendarView?${params.toString()}`
  const page = await g.request<{ value: RawEvent[] }>(path, {
    headers: { Prefer: 'outlook.timezone="UTC"' }
  })
  return (page.value ?? []).map((raw) => {
    const event = toEvent(raw)
    return calendarKey ? { ...event, calendarKey } : event
  })
}

/**
 * One event exactly as Graph returns it, for the calendar's "Graph data" view. It shows where an
 * address really lives — the location object, the locations collection, or the body text.
 */
export async function rawEvent(g: Graph, base: string, eventId: string): Promise<unknown> {
  if (!eventId) throw new Error('Pick an event to inspect.')
  return g.request<unknown>(
    `${base}/events/${enc(eventId)}?$select=id,subject,start,end,isAllDay,location,locations,body,bodyPreview,organizer,attendees,showAs,isOnlineMeeting,webLink`,
    { headers: { Prefer: 'outlook.timezone="UTC"' } }
  )
}

type RawCalendar = {
  id: string
  name?: string
  color?: string
  isDefaultCalendar?: boolean
  canEdit?: boolean
  owner?: { name?: string; address?: string }
}

/** Graph reports a calendar colour name; the month grid needs something it can paint. */
const CALENDAR_COLORS: Record<string, string> = {
  auto: '#0f6cbd',
  lightBlue: '#4f9bd9',
  lightGreen: '#5aa469',
  lightOrange: '#d98545',
  lightGray: '#8c9bab',
  lightYellow: '#c9a227',
  lightTeal: '#3fa29b',
  lightPink: '#c0648f',
  lightBrown: '#9a7b53',
  lightRed: '#c0504d',
  maxColor: '#7a5bb0'
}

/**
 * Calendars in a mailbox. `/me/calendars` also returns calendars other people shared into that
 * mailbox once the user has added them in Outlook; shared mailboxes additionally expose their own
 * calendars here when the account has access.
 */
export async function listCalendars(g: Graph, base: string, mailbox: string): Promise<CalendarSource[]> {
  const page = await g.request<{ value: RawCalendar[] }>(
    `${base}/calendars?$top=100&$select=id,name,color,isDefaultCalendar,canEdit,owner`
  )
  return (page.value ?? []).map((calendar) => ({
    key: `${mailbox.toLowerCase()}|${calendar.id}`,
    calendarId: calendar.id,
    mailbox,
    name: calendar.name ?? 'Calendar',
    color: CALENDAR_COLORS[calendar.color ?? 'auto'] ?? CALENDAR_COLORS.auto!,
    owner: calendar.owner?.address ?? '',
    isDefault: calendar.isDefaultCalendar ?? false,
    canEdit: calendar.canEdit ?? false
  }))
}

function toGraphDateTime(iso: string): string {
  const date = new Date(iso)
  if (Number.isNaN(date.getTime())) throw new Error('Invalid date supplied for the event.')
  return date.toISOString().slice(0, 19)
}

export async function createEvent(g: Graph, base: string, input: EventInput): Promise<CalendarEvent> {
  const attendees = input.attendees
    .filter((value) => value.includes('@'))
    .map((value) => ({ emailAddress: { address: value.trim() }, type: 'required' }))
  const body = {
    subject: input.subject || '(no subject)',
    body: { contentType: 'HTML', content: input.bodyHtml || '' },
    start: { dateTime: toGraphDateTime(input.start), timeZone: 'UTC' },
    end: { dateTime: toGraphDateTime(input.end), timeZone: 'UTC' },
    isAllDay: input.isAllDay,
    location: { displayName: input.location || '' },
    attendees
  }
  const created = await g.request<RawEvent>(`${base}/events`, {
    method: 'POST',
    body,
    headers: { Prefer: 'outlook.timezone="UTC"' }
  })
  return toEvent(created)
}

function recipients(list: EmailAddress[]): Array<{ emailAddress: { address: string; name?: string } }> {
  return list
    .filter((item) => item.address.includes('@'))
    .map((item) => ({
      emailAddress: item.name ? { address: item.address, name: item.name } : { address: item.address }
    }))
}

function fileAttachments(items: OutgoingAttachment[]): Array<Record<string, unknown>> {
  return items.map((item) => ({
    '@odata.type': '#microsoft.graph.fileAttachment',
    name: item.name,
    contentType: item.contentType,
    contentBytes: item.contentBytes
  }))
}

const QUOTE_DIVIDER =
  '<div style="border-top:1px solid #d8dee8;margin:18px 0 12px"></div>'

function withQuote(bodyHtml: string, quoteHtml: string): string {
  return quoteHtml ? `${bodyHtml || '<p></p>'}${QUOTE_DIVIDER}${quoteHtml}` : bodyHtml
}

/**
 * Only a real permission denial should trigger the /me retry. A 404 here normally means the
 * original message is gone, and retrying would send an unthreaded new message instead.
 */
function isPermissionDenied(error: unknown): boolean {
  if (!(error instanceof GraphError) || error.status !== 403) return false
  return (
    error.code === 'ErrorAccessDenied' ||
    error.code === 'ErrorSendAsDenied' ||
    error.code === 'ErrorInvalidUser' ||
    error.code === 'Authorization_RequestDenied'
  )
}

/**
 * Forwards a message straight to fixed recipients: Exchange builds the draft (quote, attachments),
 * Courier only sets who it goes to.
 */
export async function forwardTo(
  g: Graph,
  base: string,
  messageId: string,
  to: EmailAddress[]
): Promise<void> {
  const draft = await g.request<{ id: string }>(`${base}/messages/${enc(messageId)}/createForward`, {
    method: 'POST'
  })
  await g.request(`${base}/messages/${enc(draft.id)}`, {
    method: 'PATCH',
    body: { toRecipients: recipients(to) }
  })
  await g.request(`${base}/messages/${enc(draft.id)}/send`, { method: 'POST' })
}

/**
 * Builds the message that will be sent. Replies and forwards start from Exchange's
 * createReply/createForward so the thread, quoted body and carried attachments are correct; new
 * messages start as an empty draft. From is only set when it is not the mailbox's own address,
 * which is where Exchange's Send As / Send on Behalf decision comes in.
 */
async function createDraftMessage(
  g: Graph,
  base: string,
  payload: ComposeRequest,
  from?: EmailAddress
): Promise<DraftSaveResult> {
  const isReply = payload.mode !== 'new' && !!payload.replyToId
  let draftId: string
  let quote = payload.quoteHtml
  if (isReply) {
    const action =
      payload.mode === 'reply' ? 'createReply' : payload.mode === 'replyAll' ? 'createReplyAll' : 'createForward'
    const draft = await g.request<{ id: string }>(
      `${base}/messages/${enc(payload.replyToId!)}/${action}`,
      { method: 'POST' }
    )
    draftId = draft.id
    const existing = await g.request<{ body?: { content?: string } }>(
      `${base}/messages/${enc(draftId)}?$select=body`
    )
    quote = existing.body?.content || payload.quoteHtml
  } else {
    const draft = await g.request<{ id: string }>(`${base}/messages`, { method: 'POST', body: {} })
    draftId = draft.id
  }
  // The generated draft is the message that actually gets sent, so the composer's fields have to be
  // applied to it. A forward starts with no recipients at all, and an edited subject would
  // otherwise be ignored.
  await g.request(`${base}/messages/${enc(draftId)}`, {
    method: 'PATCH',
    body: {
      subject: payload.subject,
      body: { contentType: 'HTML', content: withQuote(payload.bodyHtml, quote) },
      toRecipients: recipients(payload.to),
      ccRecipients: recipients(payload.cc),
      bccRecipients: recipients(payload.bcc),
      ...(from
        ? { from: { emailAddress: { address: from.address, name: from.name || undefined } } }
        : {})
    }
  })
  return { id: draftId, quote }
}

async function postInlineAttachments(
  g: Graph,
  base: string,
  draftId: string,
  attachments: OutgoingAttachment[]
): Promise<void> {
  for (const attachment of attachments) {
    await g.request(`${base}/messages/${enc(draftId)}/attachments`, {
      method: 'POST',
      body: fileAttachments([attachment])[0]
    })
  }
}

/** Applies the composer's fields to a draft that already exists, keeping its id and attachments. */
async function updateDraft(
  g: Graph,
  base: string,
  draftId: string,
  payload: ComposeRequest,
  from?: EmailAddress
): Promise<void> {
  await g.request(`${base}/messages/${enc(draftId)}`, {
    method: 'PATCH',
    body: {
      subject: payload.subject,
      body: { contentType: 'HTML', content: withQuote(payload.bodyHtml, payload.quoteHtml) },
      toRecipients: recipients(payload.to),
      ccRecipients: recipients(payload.cc),
      bccRecipients: recipients(payload.bcc),
      ...(from
        ? { from: { emailAddress: { address: from.address, name: from.name || undefined } } }
        : {})
    }
  })
}

/**
 * Saves the composer's message in Drafts: Exchange builds it the first time (so replies and
 * forwards keep their thread), and every later save updates that same draft.
 */
export async function saveDraft(
  g: Graph,
  base: string,
  payload: ComposeRequest,
  from?: EmailAddress,
  draftId?: string | null
): Promise<DraftSaveResult> {
  if (draftId) {
    await updateDraft(g, base, draftId, payload, from)
    return { id: draftId, quote: payload.quoteHtml }
  }
  return await createDraftMessage(g, base, payload, from)
}

/** Adds one file to a saved draft; its bytes go inline, so it has to be under the inline limit. */
export async function attachToDraft(
  g: Graph,
  base: string,
  draftId: string,
  attachment: OutgoingAttachment
): Promise<void> {
  await postInlineAttachments(g, base, draftId, [attachment])
}

export async function sendDraft(g: Graph, base: string, draftId: string): Promise<void> {
  await g.request(`${base}/messages/${enc(draftId)}/send`, { method: 'POST' })
}

/** Permanently removes a draft that never went out, along with any uploaded bytes. */
export async function discardDraft(g: Graph, base: string, draftId: string): Promise<void> {
  await g.request(`${base}/messages/${enc(draftId)}`, { method: 'DELETE' })
}

/** Reserves a chunked upload slot on one of a draft's attachments. */
export async function createAttachmentSession(
  g: Graph,
  base: string,
  draftId: string,
  item: PendingAttachment
): Promise<{ uploadUrl: string }> {
  const session = await g.request<{ uploadUrl?: string }>(
    `${base}/messages/${enc(draftId)}/attachments/createUploadSession`,
    {
      method: 'POST',
      body: { AttachmentItem: { attachmentType: 'file', name: item.name, size: item.size } }
    }
  )
  if (!session.uploadUrl) throw new Error('Microsoft did not return an upload address for the attachment.')
  return { uploadUrl: session.uploadUrl }
}

/**
 * Sends one byte range to the pre-authenticated upload address. Graph wants ranges that are
 * multiples of 320 KiB (the last one may be shorter) and replies 200/201 once the file is complete.
 */
export async function uploadAttachmentChunk(
  uploadUrl: string,
  start: number,
  total: number,
  bytes: Uint8Array
): Promise<void> {
  const end = start + bytes.byteLength - 1
  // fetch wants an ArrayBuffer here, not a typed-array view that may share a larger buffer.
  const body = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer
  const response = await fetch(uploadUrl, {
    method: 'PUT',
    headers: {
      'Content-Type': 'application/octet-stream',
      'Content-Range': `bytes ${start}-${end}/${total}`
    },
    body
  })
  if (response.ok) return
  const detail = await response.text().catch(() => '')
  throw new Error(`The attachment upload failed (${response.status}). ${detail.slice(0, 300)}`.trim())
}

/**
 * Replies and forwards go through Exchange's createReply/createForward so the thread, quoted body
 * and forward attachments are correct. The generated draft body already contains the quoted
 * message, so the composer's text is prepended to it.
 */
async function sendViaDraft(
  g: Graph,
  base: string,
  payload: ComposePayload,
  from?: EmailAddress
): Promise<void> {
  const draft = await createDraftMessage(g, base, payload, from)
  await postInlineAttachments(g, base, draft.id, payload.attachments)
  await sendDraft(g, base, draft.id)
}

async function sendDirect(
  g: Graph,
  base: string,
  payload: ComposePayload,
  from: EmailAddress
): Promise<void> {
  const message: Record<string, unknown> = {
    subject: payload.subject,
    body: { contentType: 'HTML', content: withQuote(payload.bodyHtml, payload.quoteHtml) },
    toRecipients: recipients(payload.to),
    ccRecipients: recipients(payload.cc),
    bccRecipients: recipients(payload.bcc),
    from: { emailAddress: { address: from.address, name: from.name || undefined } }
  }
  if (payload.attachments.length) message.attachments = fileAttachments(payload.attachments)
  await g.request(`${base}/sendMail`, { method: 'POST', body: { message, saveToSentItems: true } })
}

/**
 * Sends a message, honouring the chosen From identity.
 *
 * - From matches the mailbox being composed in: send through that mailbox, so it lands in that
 *   mailbox's Sent Items.
 * - From is another address (send as / send on behalf): Graph requires the `from` property and
 *   Exchange decides between Send As and Send on Behalf based on the permissions it granted.
 */
export async function sendMessage(
  g: Graph,
  options: { base: string; mailbox: string; selfAddress: string; payload: ComposePayload }
): Promise<void> {
  const { base, mailbox, selfAddress, payload } = options
  const owner = mailbox || selfAddress
  const fromIsOwner = sameAddress(payload.from.address, owner)
  const isReply = payload.mode !== 'new' && !!payload.replyToId

  if (fromIsOwner) {
    try {
      if (isReply) return await sendViaDraft(g, base, payload, fromIsOwner ? undefined : payload.from)
      return await sendDirect(g, base, payload, payload.from)
    } catch (error) {
      // A delegated mailbox can refuse its own send path while the account can still send as it
      // through /me: Full Access may be missing, or Exchange may have parked the mailbox on
      // another server for a move. Send As / Send on Behalf decides whether Exchange accepts it.
      const retryThroughSelf =
        !!mailbox && (isPermissionDenied(error) || isMailboxMoveInTransit(error))
      if (retryThroughSelf) {
        try {
          return await sendDirect(g, '/me', payload, payload.from)
        } catch (fallback) {
          // The mailbox's own problem says more than a Send As denial that only happened because
          // of it, so keep the original error when the mailbox is the one being moved.
          throw isMailboxMoveInTransit(error) ? error : fallback
        }
      }
      throw error
    }
  }

  return await sendDirect(g, '/me', payload, payload.from)
}
