import type {
  AccountConfig,
  ApiResult,
  AppConfig,
  CalendarEvent,
  CalendarSource,
  CategoryInfo,
  ComposePayload,
  ComposeRequest,
  ConfigPatch,
  Contact,
  ContactInput,
  DraftSaveResult,
  EventInput,
  FavouriteFolder,
  MailboxContext,
  MailFolder,
  MessageDetail,
  MessageHeader,
  MessageListPage,
  MessageSummary,
  MailTemplate,
  OutgoingAttachment,
  MessageQuery,
  PendingAttachment,
  QuickAction,
  QuickActionResult,
  RecipientSuggestion,
  TaskInput,
  TaskItem,
  TaskList
} from '@shared/types'
import { accessTokenFor, redirectUri, signIn as startSignIn } from './auth'
import { markMailSeen } from './notifications'
import { callQuickActionEndpoint, endpointUrl, quickActionFields } from './quickActions'
import {
  addFavourite,
  deleteTokens,
  loadConfig,
  loadTokens,
  removeAccount,
  removeFavourite,
  removeQuickAction,
  removeTemplate,
  reorderFavourites,
  saveConfig,
  saveQuickAction,
  saveTemplate,
  saveTokens,
  updateAccount,
  upsertAccount
} from './config'
import {
  Graph,
  attachToDraft,
  createAttachmentSession,
  createContact,
  createEvent,
  createTask,
  deleteContact,
  deleteMessage,
  deleteTask,
  describeGraphError,
  discardDraft,
  forwardTo,
  listMasterCategories,
  setMessageCategories,
  getAttachment,
  getMessage,
  getMessageHeaders,
  invalidateFolders,
  invalidateRecipientSuggestions,
  listCalendars,
  listContacts,
  listEvents,
  listFolders,
  listMessages,
  listRecipientSuggestions,
  listTaskLists,
  listTasks,
  listThread,
  mailboxBase,
  moveMessage,
  rawEvent,
  sameAddress,
  saveDraft,
  sendDraft,
  sendMessage,
  setFlagged,
  setRead,
  setTaskStatus,
  updateContact,
  updateTask,
  uploadAttachmentChunk
} from './graph'

const MAX_INLINE_TOTAL = 3 * 1024 * 1024
const MAX_UPLOAD_TOTAL = 150 * 1024 * 1024

type Route = (...args: any[]) => unknown

async function accountOrThrow(accountId: string): Promise<AccountConfig> {
  const config = await loadConfig()
  const account = config.accounts.find((item) => item.id === accountId)
  if (!account) throw new Error('This account is no longer signed in. Open Settings and sign in again.')
  return account
}

async function contextFor(
  context: MailboxContext
): Promise<{ graph: Graph; base: string; account: AccountConfig; cacheKey: string }> {
  const config = await loadConfig()
  const account = config.accounts.find((item) => item.id === context.accountId)
  if (!account) throw new Error('This account is no longer signed in. Open Settings and sign in again.')
  const mailbox = context.mailbox.trim()
  if (mailbox && !account.sharedMailboxes.some((item) => sameAddress(item.address, mailbox))) {
    throw new Error('That mailbox has not been added to this account. Add it in Settings → Delegated mailboxes.')
  }
  const stored = await loadTokens(account.id)
  if (!stored) throw new Error('Sign in to Microsoft 365 again: no stored session was found for this account.')
  const { accessToken, tokens } = await accessTokenFor(stored)
  if (tokens !== stored) await saveTokens(tokens)
  return {
    graph: new Graph(() => Promise.resolve(accessToken)),
    base: mailboxBase(mailbox),
    account,
    cacheKey: `${account.id}|${mailbox.toLowerCase()}`
  }
}

function assertIdentity(account: AccountConfig, mailbox: string, fromAddress: string): void {
  const allowed = new Set<string>([
    account.address.toLowerCase(),
    ...account.sharedMailboxes.map((item) => item.address.toLowerCase()),
    ...account.sendAsIdentities.map((item) => item.address.toLowerCase())
  ])
  if (mailbox) allowed.add(mailbox.toLowerCase())
  if (!allowed.has(fromAddress.trim().toLowerCase())) {
    throw new Error('That From address is not one of this account’s identities. Add it in Settings → Send as.')
  }
}

function assertRecipients(payload: ComposePayload): void {
  const total = payload.to.length + payload.cc.length + payload.bcc.length
  if (!total) throw new Error('Add at least one recipient before sending.')
  if (!payload.from.address.includes('@')) throw new Error('Choose a valid From address.')
}

function attachmentBytes(items: ComposePayload['attachments']): number {
  return items.reduce((total, item) => total + Math.floor((item.contentBytes.length * 3) / 4), 0)
}

/** Calendars often all report Graph's `auto` colour; give duplicates a distinct one to toggle by. */
function distinctColors(sources: CalendarSource[]): CalendarSource[] {
  const palette = [
    '#0f6cbd',
    '#5aa469',
    '#d98545',
    '#7a5bb0',
    '#c0504d',
    '#3fa29b',
    '#c9a227',
    '#c0648f',
    '#8c9bab',
    '#9a7b53',
    '#4f9bd9'
  ]
  const used = new Set<string>()
  return sources.map((source) => {
    if (!used.has(source.color)) {
      used.add(source.color)
      return source
    }
    const free = palette.find((color) => !used.has(color))
    if (!free) return source
    used.add(free)
    return { ...source, color: free }
  })
}

function taskInputOrThrow(input: TaskInput): TaskInput {
  const title = input.title.trim()
  if (!title) throw new Error('Give the task a title.')
  const due = /^\d{4}-\d{2}-\d{2}$/.test(input.due.trim()) ? input.due.trim() : ''
  return {
    title,
    due,
    importance: input.importance === 'low' || input.importance === 'high' ? input.importance : 'normal',
    notes: input.notes
  }
}

function contactInputOrThrow(input: ContactInput): ContactInput {
  const displayName = input.displayName.trim()
  if (!displayName) throw new Error('Give the contact a name.')
  return {
    displayName,
    emailAddresses: input.emailAddresses
      .map((item) => ({ name: (item.name ?? '').trim(), address: item.address.trim() }))
      .filter((item) => item.address.includes('@')),
    companyName: input.companyName.trim(),
    jobTitle: input.jobTitle.trim(),
    mobilePhone: input.mobilePhone.trim(),
    businessPhones: input.businessPhones.map((value) => value.trim()).filter(Boolean)
  }
}

const routes: Record<string, Route> = {
  'auth:redirectUri': (): string => redirectUri(),

  'config:get': (): Promise<AppConfig> => loadConfig(),

  'config:save': (patch: ConfigPatch): Promise<AppConfig> => saveConfig(patch),

  'notify:seen': async (mailbox = ''): Promise<void> => markMailSeen(mailbox),

  'auth:signIn': async (): Promise<AppConfig> => {
    const config = await loadConfig()
    if (!config.clientId) {
      throw new Error('Add your Entra application (client) ID in Settings before signing in.')
    }
    const { tokens, account } = await startSignIn(config.clientId, config.tenant)
    const graph = new Graph(() => Promise.resolve(tokens.accessToken))
    let address = account.username
    let displayName = account.name || account.username
    try {
      const me = await graph.request<{ displayName?: string; mail?: string; userPrincipalName?: string }>(
        '/me?$select=displayName,mail,userPrincipalName'
      )
      address = me.mail || me.userPrincipalName || address
      displayName = me.displayName || displayName
    } catch {
      // Fall back to the id token values.
    }
    await saveTokens(tokens)
    return upsertAccount({
      id: account.id,
      username: account.username || address,
      displayName,
      address,
      tenantId: account.tenantId,
      sharedMailboxes: [],
      sendAsIdentities: []
    })
  },

  'auth:signOut': async (accountId: string): Promise<AppConfig> => {
    await deleteTokens(accountId)
    return removeAccount(accountId)
  },

  'account:addMailbox': async (accountId: string, rawAddress: string): Promise<AppConfig> => {
    const account = await accountOrThrow(accountId)
    const address = rawAddress.trim().toLowerCase()
    if (!/^[^@\s]+@[^@\s]+$/.test(address)) throw new Error('Enter a full email address, for example shared@contoso.com.')
    if (sameAddress(address, account.address)) throw new Error('That is your own mailbox.')
    const stored = await loadTokens(account.id)
    if (!stored) throw new Error('Sign in to Microsoft 365 again: no stored session was found for this account.')
    const { accessToken, tokens } = await accessTokenFor(stored)
    if (tokens !== stored) await saveTokens(tokens)
    const graph = new Graph(() => Promise.resolve(accessToken))
    try {
      await graph.request(`/users/${encodeURIComponent(address)}/mailFolders/inbox?$select=id,displayName`)
    } catch (error) {
      const detail = describeGraphError(error).message
      throw new Error(
        `Could not open ${address}. Check that the mailbox exists and that you have Full Access (or delegated folder) permission to it. ${detail}`
      )
    }
    const sharedMailboxes = [...account.sharedMailboxes, { address, displayName: address }]
    invalidateFolders(`${account.id}|${address}`)
    return updateAccount(account.id, { sharedMailboxes })
  },

  'account:removeMailbox': async (accountId: string, address: string): Promise<AppConfig> => {
    const account = await accountOrThrow(accountId)
    invalidateFolders(`${account.id}|${address.toLowerCase()}`)
    return updateAccount(account.id, {
      sharedMailboxes: account.sharedMailboxes.filter((item) => !sameAddress(item.address, address))
    })
  },

  'account:addSendAs': async (
    accountId: string,
    rawAddress: string,
    displayName: string
  ): Promise<AppConfig> => {
    const account = await accountOrThrow(accountId)
    const address = rawAddress.trim().toLowerCase()
    if (!/^[^@\s]+@[^@\s]+$/.test(address)) throw new Error('Enter a full email address, for example support@contoso.com.')
    if (account.sendAsIdentities.some((item) => sameAddress(item.address, address))) {
      throw new Error('That address is already in the Send as list.')
    }
    return updateAccount(account.id, {
      sendAsIdentities: [...account.sendAsIdentities, { address, displayName: displayName.trim() || address }]
    })
  },

  'account:removeSendAs': async (accountId: string, address: string): Promise<AppConfig> => {
    const account = await accountOrThrow(accountId)
    return updateAccount(account.id, {
      sendAsIdentities: account.sendAsIdentities.filter((item) => !sameAddress(item.address, address))
    })
  },

  'quick:save': async (action: QuickAction): Promise<AppConfig> => {
    const url = (action.url ?? '').trim()
    if (!action.forwardTo.length && !action.folderId && !url) {
      throw new Error('A quick action needs a forward address, a folder to move to, or an endpoint URL.')
    }
    if (url) {
      const parsed = endpointUrl(url)
      if (!parsed || (parsed.protocol !== 'https:' && parsed.protocol !== 'http:')) {
        throw new Error('Enter a full endpoint URL starting with https://, for example https://example.com/hook.')
      }
    }
    return saveQuickAction({ ...action, url })
  },

  'quick:remove': async (id: string): Promise<AppConfig> => removeQuickAction(id),

  'templates:save': async (template: MailTemplate): Promise<AppConfig> => {
    if (!template.name.trim()) throw new Error('Give the template a name.')
    return saveTemplate(template)
  },

  'templates:remove': async (id: string): Promise<AppConfig> => removeTemplate(id),

  'quick:run': async (
    context: MailboxContext,
    messageId: string,
    actionId: string
  ): Promise<QuickActionResult> => {
    const config = await loadConfig()
    const action = config.quickActions.find((item) => item.id === actionId)
    if (!action) throw new Error('That quick action no longer exists. Open Settings to update it.')
    const mailbox = context.mailbox.trim()
    if (action.folderId && action.mailbox !== mailbox) {
      throw new Error(
        `This action files the message into ${action.mailbox || 'your own mailbox'}. Open that mailbox first.`
      )
    }
    const { graph, base, cacheKey } = await contextFor(context)

    // The endpoint goes first: if it fails, the message has not been forwarded or moved yet.
    const called = Boolean(action.url)
    if (called) {
      const message = await getMessage(graph, base, messageId)
      await callQuickActionEndpoint(action, quickActionFields(message, mailbox))
    }

    const forwarded = action.forwardTo.length > 0
    if (forwarded) {
      await forwardTo(
        graph,
        base,
        messageId,
        action.forwardTo.map((address) => ({ name: '', address }))
      )
    }
    const moved = Boolean(action.folderId)
    if (action.folderId) {
      await moveMessage(graph, base, messageId, action.folderId)
      invalidateFolders(cacheKey)
    }
    return { forwarded, moved, called }
  },

  'favourites:add': async (favourite: FavouriteFolder): Promise<AppConfig> => addFavourite(favourite),

  'favourites:reorder': async (keys: string[]): Promise<AppConfig> => reorderFavourites(keys),

  'favourites:remove': async (key: string): Promise<AppConfig> => removeFavourite(key),

  'mail:folders': async (context: MailboxContext, refresh?: boolean): Promise<MailFolder[]> => {
    const { graph, base, cacheKey } = await contextFor(context)
    return listFolders(graph, base, cacheKey, refresh === true)
  },

  'mail:messages': async (context: MailboxContext, query: MessageQuery): Promise<MessageListPage> => {
    const { graph, base } = await contextFor(context)
    return listMessages(graph, base, query)
  },

  'mail:message': async (context: MailboxContext, id: string): Promise<MessageDetail> => {
    const { graph, base } = await contextFor(context)
    return getMessage(graph, base, id)
  },

  /** Raw internet headers, read only when someone asks to see them. */
  'mail:headers': async (context: MailboxContext, id: string): Promise<MessageHeader[]> => {
    const { graph, base } = await contextFor(context)
    return getMessageHeaders(graph, base, id)
  },

  'mail:thread': async (context: MailboxContext, conversationId: string): Promise<MessageSummary[]> => {
    const { graph, base } = await contextFor(context)
    return listThread(graph, base, conversationId)
  },

  /** Contacts and previous correspondents, for the composer's To/Cc suggestions. */
  'mail:recipients': async (context: MailboxContext): Promise<RecipientSuggestion[]> => {
    const { graph, base, cacheKey } = await contextFor(context)
    return listRecipientSuggestions(graph, base, cacheKey)
  },

  'mail:markRead': async (context: MailboxContext, id: string, isRead: boolean): Promise<void> => {
    const { graph, base, cacheKey } = await contextFor(context)
    await setRead(graph, base, id, isRead)
    invalidateFolders(cacheKey)
  },

  'mail:setFlag': async (context: MailboxContext, id: string, flagged: boolean): Promise<void> => {
    const { graph, base } = await contextFor(context)
    await setFlagged(graph, base, id, flagged)
  },

  'mail:delete': async (context: MailboxContext, id: string): Promise<void> => {
    const { graph, base } = await contextFor(context)
    await deleteMessage(graph, base, id)
  },

  'mail:categories': async (context: MailboxContext): Promise<CategoryInfo[]> => {
    const { graph, base } = await contextFor(context)
    return listMasterCategories(graph, base)
  },

  'mail:setCategories': async (
    context: MailboxContext,
    id: string,
    categories: string[]
  ): Promise<string[]> => {
    const clean = [...new Set(categories.map((name) => name.trim()).filter(Boolean))].slice(0, 25)
    const { graph, base } = await contextFor(context)
    return setMessageCategories(graph, base, id, clean)
  },

  'mail:move': async (context: MailboxContext, id: string, destinationId: string): Promise<void> => {
    const { graph, base, cacheKey } = await contextFor(context)
    if (!destinationId) throw new Error('Pick a folder to move the message to.')
    await moveMessage(graph, base, id, destinationId)
    invalidateFolders(cacheKey)
  },

  /** Returns the raw bytes so the page can hand them to the browser's downloader. */
  'mail:attachment': async (context: MailboxContext, messageId: string, attachmentId: string) => {
    const { graph, base } = await contextFor(context)
    const attachment = await getAttachment(graph, base, messageId, attachmentId)
    if (!attachment.contentBytes) throw new Error('That attachment has no downloadable content.')
    return attachment
  },

  'mail:send': async (context: MailboxContext, payload: ComposePayload): Promise<void> => {
    const { graph, base, account, cacheKey } = await contextFor(context)
    assertIdentity(account, context.mailbox, payload.from.address)
    assertRecipients(payload)
    if (attachmentBytes(payload.attachments) > MAX_INLINE_TOTAL) {
      throw new Error(
        'That is more than one send request can carry. Reload the extension so the composer can use the attachment upload path.'
      )
    }
    await sendMessage(graph, { base, mailbox: context.mailbox, selfAddress: account.address, payload })
    invalidateFolders(cacheKey)
    // The new recipients should be offered next time without waiting for the cache to lapse.
    invalidateRecipientSuggestions(cacheKey)
  },

  /** Saves the composer's draft: created the first time, then updated on every later save. */
  'mail:saveDraft': async (
    context: MailboxContext,
    draftId: string | null,
    payload: ComposeRequest
  ): Promise<DraftSaveResult> => {
    const { graph, base, account, cacheKey } = await contextFor(context)
    assertIdentity(account, context.mailbox, payload.from.address)
    const owner = context.mailbox || account.address
    const saved = await saveDraft(
      graph,
      base,
      payload,
      sameAddress(payload.from.address, owner) ? undefined : payload.from,
      draftId
    )
    invalidateFolders(cacheKey)
    return saved
  },

  /** Adds one attachment to an already saved draft; its own size decides inline versus upload. */
  'mail:attach': async (
    context: MailboxContext,
    draftId: string,
    attachment: OutgoingAttachment
  ): Promise<void> => {
    if (!draftId) throw new Error('The draft was lost. Save it again.')
    if (attachment.size > MAX_INLINE_TOTAL) {
      throw new Error('Only attachments under 3 MB can be added inline. Larger files need an upload session.')
    }
    const { graph, base } = await contextFor(context)
    await attachToDraft(graph, base, draftId, attachment)
  },

  'mail:sendDraft': async (context: MailboxContext, draftId: string): Promise<void> => {
    if (!draftId) throw new Error('The message draft was lost. Try sending again.')
    const { graph, base, cacheKey } = await contextFor(context)
    await sendDraft(graph, base, draftId)
    invalidateFolders(cacheKey)
    invalidateRecipientSuggestions(cacheKey)
  },

  'mail:discard': async (context: MailboxContext, draftId: string): Promise<void> => {
    if (!draftId) return
    const { graph, base, cacheKey } = await contextFor(context)
    await discardDraft(graph, base, draftId)
    invalidateFolders(cacheKey)
  },

  /** Reserves a chunked upload slot on a draft attachment. */
  'mail:uploadSession': async (
    context: MailboxContext,
    draftId: string,
    item: PendingAttachment
  ): Promise<{ uploadUrl: string }> => {
    const { graph, base } = await contextFor(context)
    if (!(item.size > MAX_INLINE_TOTAL && item.size <= MAX_UPLOAD_TOTAL)) {
      throw new Error('Upload sessions are only used for files between 3 MB and 150 MB.')
    }
    if (!item.name.trim()) throw new Error('That attachment has no file name.')
    return createAttachmentSession(graph, base, draftId, item)
  },

  /** Puts one byte range of a file at the pre-authenticated address Graph handed out. */
  'mail:uploadChunk': async (
    uploadUrl: string,
    start: number,
    total: number,
    chunk: string
  ): Promise<void> => {
    let parsed: URL
    try {
      parsed = new URL(uploadUrl)
    } catch {
      throw new Error('Microsoft returned an invalid upload address. Try sending again.')
    }
    if (parsed.protocol !== 'https:') {
      throw new Error('Microsoft returned an invalid upload address. Try sending again.')
    }
    const bytes = Uint8Array.from(atob(chunk), (char) => char.charCodeAt(0))
    if (!bytes.length || start < 0 || start + bytes.length > total) {
      throw new Error('That attachment chunk does not fit the file. Try sending again.')
    }
    await uploadAttachmentChunk(uploadUrl, start, total, bytes)
  },

  'contacts:list': async (context: MailboxContext): Promise<Contact[]> => {
    const { graph, base } = await contextFor(context)
    return listContacts(graph, base)
  },

  'contacts:create': async (context: MailboxContext, input: ContactInput): Promise<Contact> => {
    const { graph, base } = await contextFor(context)
    return createContact(graph, base, contactInputOrThrow(input))
  },

  'contacts:update': async (context: MailboxContext, id: string, input: ContactInput): Promise<Contact> => {
    const { graph, base } = await contextFor(context)
    return updateContact(graph, base, id, contactInputOrThrow(input))
  },

  'contacts:delete': async (context: MailboxContext, id: string): Promise<void> => {
    const { graph, base } = await contextFor(context)
    await deleteContact(graph, base, id)
  },

  /** Calendars of the signed-in mailbox plus those of every configured shared mailbox. */
  'calendar:calendars': async (context: MailboxContext): Promise<CalendarSource[]> => {
    const { graph, base, account } = await contextFor(context)
    const active = context.mailbox.trim()
    const sources = await listCalendars(graph, base, active)
    const others = account.sharedMailboxes.filter((item) => !sameAddress(item.address, active))
    const shared = await Promise.allSettled(
      others.map((item) => listCalendars(graph, mailboxBase(item.address), item.address))
    )
    for (const result of shared) {
      // A mailbox can be reachable for mail but not expose its calendar; skip those quietly.
      if (result.status === 'fulfilled') sources.push(...result.value)
    }
    return distinctColors(sources)
  },

  'calendar:events': async (
    context: MailboxContext,
    start: string,
    end: string,
    sources?: CalendarSource[]
  ): Promise<CalendarEvent[]> => {
    const { graph, base } = await contextFor(context)
    if (!sources?.length) return listEvents(graph, base, start, end)
    const results = await Promise.allSettled(
      sources.map((source) =>
        listEvents(graph, mailboxBase(source.mailbox), start, end, source.calendarId, source.key)
      )
    )
    const events: CalendarEvent[] = []
    let failure: unknown = null
    for (const result of results) {
      if (result.status === 'fulfilled') events.push(...result.value)
      else failure = result.reason
    }
    if (!events.length && failure) throw failure
    return events
  },

  'calendar:create': async (context: MailboxContext, input: EventInput): Promise<CalendarEvent> => {
    const { graph, base } = await contextFor(context)
    return createEvent(graph, base, input)
  },

  /**
   * One event as Graph returns it, for the calendar's "Graph data" view. `mailbox` is the calendar's
   * owner, which can differ from the mailbox selected in the toolbar.
   */
  'calendar:raw': async (
    context: MailboxContext,
    eventId: string,
    mailbox?: string
  ): Promise<unknown> => {
    const source = (mailbox ?? context.mailbox ?? '').trim()
    const { graph, base } = await contextFor({ ...context, mailbox: source })
    return rawEvent(graph, base, eventId)
  },

  /**
   * Microsoft To Do is personal to the signed-in account, so tasks always run against /me rather
   * than the selected mailbox.
   */
  'tasks:lists': async (context: MailboxContext): Promise<TaskList[]> => {
    const { graph } = await contextFor(context)
    return listTaskLists(graph)
  },

  'tasks:list': async (context: MailboxContext, listId: string): Promise<TaskItem[]> => {
    if (!listId) throw new Error('Pick a task list.')
    const { graph } = await contextFor(context)
    return listTasks(graph, listId)
  },

  'tasks:create': async (
    context: MailboxContext,
    listId: string,
    input: TaskInput
  ): Promise<TaskItem> => {
    if (!listId) throw new Error('Pick a task list.')
    const { graph } = await contextFor(context)
    return createTask(graph, listId, taskInputOrThrow(input))
  },

  'tasks:update': async (
    context: MailboxContext,
    listId: string,
    taskId: string,
    input: TaskInput
  ): Promise<TaskItem> => {
    const { graph } = await contextFor(context)
    return updateTask(graph, listId, taskId, taskInputOrThrow(input))
  },

  'tasks:status': async (
    context: MailboxContext,
    listId: string,
    taskId: string,
    completed: boolean
  ): Promise<TaskItem> => {
    const { graph } = await contextFor(context)
    return setTaskStatus(graph, listId, taskId, completed === true)
  },

  'tasks:delete': async (
    context: MailboxContext,
    listId: string,
    taskId: string
  ): Promise<void> => {
    const { graph } = await contextFor(context)
    await deleteTask(graph, listId, taskId)
  }
}

/**
 * Message router for the extension page. The page sends `{ channel, args }`; every reply is an
 * ApiResult so failures survive the process boundary as data rather than as a lost port.
 */
export function registerHandlers(): void {
  chrome.runtime.onMessage.addListener((message: unknown, _sender, sendResponse) => {
    const request = message as { channel?: string; args?: unknown[] } | undefined
    const route = request?.channel ? routes[request.channel] : undefined
    if (!route) return false
    void (async () => {
      try {
        const data = await route(...(request?.args ?? []))
        sendResponse({ ok: true, data } satisfies ApiResult<unknown>)
      } catch (error) {
        const err = error instanceof Error ? error : new Error(String(error))
        const code = (error as { code?: unknown } | undefined)?.code
        console.error(`[courier] ${request?.channel} failed:`, err.message)
        sendResponse({
          ok: false,
          error: { message: describeGraphError(err).message, code: typeof code === 'string' ? code : undefined }
        } satisfies ApiResult<unknown>)
      }
    })()
    // Keeps the channel open for the async reply.
    return true
  })
}
