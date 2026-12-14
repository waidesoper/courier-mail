import type {
  ApiResult,
  AppConfig,
  CalendarEvent,
  CalendarSource,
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
  MessageQuery,
  MessageSummary,
  MailTemplate,
  CategoryInfo,
  OutgoingAttachment,
  QuickAction,
  QuickActionResult,
  RecipientSuggestion,
  SaveAttachmentResult,
  TaskInput,
  TaskItem,
  TaskList
} from '@shared/types'

/** Graph's ceiling for one attachment POSTed inline; larger files need an upload session. */
const MAX_INLINE_FILE = 3 * 1024 * 1024
/** Base64 adds a third, so this much raw data still fits Graph's 4 MB write request limit. */
const MAX_INLINE_TOTAL = 3 * 1024 * 1024
/** Graph's upload-session ceiling; the tenant's own message-size limit can be lower. */
export const MAX_ATTACHMENT_TOTAL = 150 * 1024 * 1024
/** Graph wants upload ranges in multiples of 320 KiB, except for the last one. */
const UPLOAD_CHUNK = 10 * 320 * 1024

type AttachmentPayload = { name: string; contentType: string; contentBytes: string }

/** A file the composer keeps as-is until send time, so big files never sit in memory as base64. */
export type PickedAttachment = {
  name: string
  contentType: string
  size: number
  file: File
}

async function call<T>(channel: string, ...args: unknown[]): Promise<T> {
  if (typeof chrome === 'undefined' || !chrome.runtime?.id) {
    throw new Error('Courier has to run as a Chrome extension. Load the built dist folder from chrome://extensions.')
  }
  let response: ApiResult<T> | undefined
  try {
    response = (await chrome.runtime.sendMessage({ channel, args })) as ApiResult<T> | undefined
  } catch (error) {
    const detail = error instanceof Error ? error.message : String(error)
    throw new Error(`Courier could not reach its background worker. Reload the extension. (${detail})`)
  }
  if (!response) {
    throw new Error('Courier’s background worker returned no response. Reload the extension from chrome://extensions.')
  }
  if (!response.ok) {
    const error = new Error(response.error.message)
    if (response.error.code) (error as Error & { code?: string }).code = response.error.code
    throw error
  }
  return response.data
}

function base64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer)
  let binary = ''
  const chunk = 0x8000
  for (let index = 0; index < bytes.length; index += chunk) {
    binary += String.fromCharCode(...bytes.subarray(index, index + chunk))
  }
  return btoa(binary)
}

/** Opens the browser's file picker; the extension page owns reading the chosen files. */
function pickAttachments(): Promise<PickedAttachment[]> {
  return new Promise((resolve, reject) => {
    const input = document.createElement('input')
    input.type = 'file'
    input.multiple = true
    input.addEventListener('cancel', () => resolve([]))
    input.addEventListener('change', () => {
      const files = Array.from(input.files ?? [])
      if (!files.length) return resolve([])
      let total = 0
      for (const file of files) {
        total += file.size
        if (file.size > MAX_ATTACHMENT_TOTAL || total > MAX_ATTACHMENT_TOTAL) {
          reject(new Error('Attachments are limited to 150 MB in total for a single message.'))
          return
        }
      }
      resolve(
        files.map((file) => ({
          name: file.name,
          contentType: file.type || 'application/octet-stream',
          size: file.size,
          file
        }))
      )
    })
    input.click()
  })
}

/** The bytes of one attachment as an object URL, for inline viewing or the browser's downloader. */
function attachmentUrl(attachment: AttachmentPayload, contentType: string): string {
  const bytes = Uint8Array.from(atob(attachment.contentBytes), (char) => char.charCodeAt(0))
  return URL.createObjectURL(new Blob([bytes], { type: contentType }))
}

async function encodeAttachment(item: PickedAttachment): Promise<OutgoingAttachment> {
  const buffer = await item.file.arrayBuffer()
  return {
    name: item.name,
    contentType: item.contentType,
    contentBytes: base64(buffer),
    size: buffer.byteLength
  }
}

/** Attaches one file to a saved draft: inline when small, through an upload session when not. */
async function attachFileToDraft(
  context: MailboxContext,
  draftId: string,
  item: PickedAttachment,
  onProgress?: (status: string) => void
): Promise<void> {
  if (item.size <= MAX_INLINE_FILE) {
    onProgress?.(`Attaching ${item.name}…`)
    await call<void>('mail:attach', context, draftId, await encodeAttachment(item))
    return
  }
  const session = await call<{ uploadUrl: string }>('mail:uploadSession', context, draftId, {
    name: item.name,
    contentType: item.contentType,
    size: item.size
  })
  for (let start = 0; start < item.size; start += UPLOAD_CHUNK) {
    const end = Math.min(start + UPLOAD_CHUNK, item.size)
    const chunk = await item.file.slice(start, end).arrayBuffer()
    await call<void>('mail:uploadChunk', session.uploadUrl, start, item.size, base64(chunk))
    onProgress?.(`Attaching ${item.name} — ${Math.round((end / item.size) * 100)}%`)
  }
}

/** Files that did reach the draft before a later attachment failed, so a retry skips them. */
export class DraftSaveError extends Error {
  readonly draftId: string
  readonly quote: string
  readonly attached: PickedAttachment[]

  constructor(message: string, draftId: string, quote: string, attached: PickedAttachment[]) {
    super(message)
    this.name = 'DraftSaveError'
    this.draftId = draftId
    this.quote = quote
    this.attached = attached
  }
}

/**
 * Saves the composer's message in Drafts: Exchange creates the draft the first time, every later
 * save updates that same message, and any file not on it yet is attached afterwards.
 */
async function saveDraft(
  context: MailboxContext,
  draftId: string | null,
  request: ComposeRequest,
  files: PickedAttachment[] = [],
  onProgress?: (status: string) => void
): Promise<DraftSaveResult & { attached: PickedAttachment[] }> {
  onProgress?.('Saving draft…')
  const saved = await call<DraftSaveResult>('mail:saveDraft', context, draftId, request)
  const attached: PickedAttachment[] = []
  try {
    for (const item of files) {
      await attachFileToDraft(context, saved.id, item, onProgress)
      attached.push(item)
    }
  } catch (error) {
    throw new DraftSaveError(errorMessage(error), saved.id, saved.quote, attached)
  }
  return { ...saved, attached }
}

/**
 * Sends a message. Files whose total fits one Graph request keep the single-request send; anything
 * bigger is built on a draft first and attached one file at a time — inline up to 3 MB, through a
 * Graph upload session above that — and the draft is sent once every file has arrived.
 */
async function send(
  context: MailboxContext,
  request: ComposeRequest,
  files: PickedAttachment[] = [],
  onProgress?: (status: string) => void,
  existingDraftId?: string
): Promise<void> {
  // A message that is already a draft is saved over that draft and sent from it, so Drafts keeps
  // its attachments and never collects a second copy.
  if (existingDraftId) {
    const draft = await saveDraft(context, existingDraftId, request, files, onProgress)
    onProgress?.('Sending…')
    await call<void>('mail:sendDraft', context, draft.id)
    return
  }
  const total = files.reduce((sum, item) => sum + item.size, 0)

  // Everything fits one Graph request (4 MB once base64 adds a third): direct send.
  if (total <= MAX_INLINE_TOTAL) {
    const inline = await Promise.all(files.map(encodeAttachment))
    await call<void>('mail:send', context, { ...request, attachments: inline })
    return
  }

  // Anything bulkier is built on a draft and attached one file at a time: inline up to 3 MB each,
  // through an upload session above that. Several medium files can top the limit together, so the
  // per-file size decides the route, never the total.
  const draft = await saveDraft(context, null, request, files, onProgress)
  onProgress?.('Sending…')
  await call<void>('mail:sendDraft', context, draft.id)
}

export const api = {
  getConfig: () => call<AppConfig>('config:get'),
  saveConfig: (patch: ConfigPatch) => call<AppConfig>('config:save', patch),
  signIn: () => call<AppConfig>('auth:signIn'),
  signOut: (accountId: string) => call<AppConfig>('auth:signOut', accountId),
  getRedirectUri: () => call<string>('auth:redirectUri'),
  addMailbox: (accountId: string, address: string) => call<AppConfig>('account:addMailbox', accountId, address),
  removeMailbox: (accountId: string, address: string) =>
    call<AppConfig>('account:removeMailbox', accountId, address),
  addSendAs: (accountId: string, address: string, displayName: string) =>
    call<AppConfig>('account:addSendAs', accountId, address, displayName),
  removeSendAs: (accountId: string, address: string) =>
    call<AppConfig>('account:removeSendAs', accountId, address),

  listFolders: (context: MailboxContext, refresh = false) =>
    call<MailFolder[]>('mail:folders', context, refresh),
  listMessages: (context: MailboxContext, query: MessageQuery) =>
    call<MessageListPage>('mail:messages', context, query),
  getMessage: (context: MailboxContext, id: string) => call<MessageDetail>('mail:message', context, id),
  /** Raw internet headers Exchange stored for a message. */
  messageHeaders: (context: MailboxContext, id: string) =>
    call<MessageHeader[]>('mail:headers', context, id),
  /** Contacts and addresses this mailbox has written to, for the composer's To/Cc suggestions. */
  recipientSuggestions: (context: MailboxContext) =>
    call<RecipientSuggestion[]>('mail:recipients', context),
  /** Every message Exchange groups under one conversation, oldest first. */
  thread: (context: MailboxContext, conversationId: string) =>
    call<MessageSummary[]>('mail:thread', context, conversationId),
  markRead: (context: MailboxContext, id: string, isRead: boolean) =>
    call<void>('mail:markRead', context, id, isRead),
  setFlag: (context: MailboxContext, id: string, flagged: boolean) =>
    call<void>('mail:setFlag', context, id, flagged),
  deleteMessage: (context: MailboxContext, id: string) => call<void>('mail:delete', context, id),
  moveMessage: (context: MailboxContext, id: string, destinationId: string) =>
    call<void>('mail:move', context, id, destinationId),
  /** Tells the worker a mailbox is being looked at, which clears its part of the toolbar marker. */
  markSeen: (mailbox: string) => call<void>('notify:seen', mailbox),
  addFavourite: (favourite: FavouriteFolder) => call<AppConfig>('favourites:add', favourite),
  saveQuickAction: (action: QuickAction) => call<AppConfig>('quick:save', action),
  removeQuickAction: (id: string) => call<AppConfig>('quick:remove', id),
  saveTemplate: (template: MailTemplate) => call<AppConfig>('templates:save', template),
  removeTemplate: (id: string) => call<AppConfig>('templates:remove', id),
  runQuickAction: (context: MailboxContext, messageId: string, actionId: string) =>
    call<QuickActionResult>('quick:run', context, messageId, actionId),
  removeFavourite: (key: string) => call<AppConfig>('favourites:remove', key),
  reorderFavourites: (keys: string[]) => call<AppConfig>('favourites:reorder', keys),
  listCategories: (context: MailboxContext) => call<CategoryInfo[]>('mail:categories', context),
  setMessageCategories: (context: MailboxContext, id: string, categories: string[]) =>
    call<string[]>('mail:setCategories', context, id, categories),
  saveAttachment: async (
    context: MailboxContext,
    messageId: string,
    attachmentId: string
  ): Promise<SaveAttachmentResult> => {
    const attachment = await call<AttachmentPayload>('mail:attachment', context, messageId, attachmentId)
    const url = attachmentUrl(attachment, attachment.contentType || 'application/octet-stream')
    const link = document.createElement('a')
    link.href = url
    link.download = attachment.name
    document.body.appendChild(link)
    link.click()
    link.remove()
    setTimeout(() => URL.revokeObjectURL(url), 60_000)
    return { path: attachment.name }
  },
  /**
   * The attachment's bytes as an object URL the page can show inline. Exchange sometimes files a
   * PDF as application/octet-stream, which browsers download instead of render, so the name wins.
   */
  attachmentPreview: async (
    context: MailboxContext,
    messageId: string,
    attachmentId: string
  ): Promise<{ url: string; name: string; contentType: string }> => {
    const attachment = await call<AttachmentPayload>('mail:attachment', context, messageId, attachmentId)
    if (!attachment.contentBytes) throw new Error('That attachment has no previewable content.')
    const contentType = /\.pdf$/i.test(attachment.name)
      ? 'application/pdf'
      : attachment.contentType || 'application/octet-stream'
    return {
      url: attachmentUrl(attachment, contentType),
      name: attachment.name,
      contentType
    }
  },
  pickAttachments,
  send,
  saveDraft,
  discardDraft: (context: MailboxContext, draftId: string) =>
    call<void>('mail:discard', context, draftId),

  listContacts: (context: MailboxContext) => call<Contact[]>('contacts:list', context),
  createContact: (context: MailboxContext, input: ContactInput) =>
    call<Contact>('contacts:create', context, input),
  updateContact: (context: MailboxContext, id: string, input: ContactInput) =>
    call<Contact>('contacts:update', context, id, input),
  deleteContact: (context: MailboxContext, id: string) => call<void>('contacts:delete', context, id),
  listCalendars: (context: MailboxContext) => call<CalendarSource[]>('calendar:calendars', context),
  listEvents: (context: MailboxContext, start: string, end: string, sources?: CalendarSource[]) =>
    call<CalendarEvent[]>('calendar:events', context, start, end, sources),
  createEvent: (context: MailboxContext, input: EventInput) =>
    call<CalendarEvent>('calendar:create', context, input),
  /** The event exactly as Graph returns it, including its raw location object and body. */
  rawEvent: (context: MailboxContext, eventId: string, mailbox?: string) =>
    call<unknown>('calendar:raw', context, eventId, mailbox),

  /** Microsoft To Do lists and their tasks, always from the signed-in user's own account. */
  taskLists: (context: MailboxContext) => call<TaskList[]>('tasks:lists', context),
  tasks: (context: MailboxContext, listId: string) => call<TaskItem[]>('tasks:list', context, listId),
  createTask: (context: MailboxContext, listId: string, input: TaskInput) =>
    call<TaskItem>('tasks:create', context, listId, input),
  updateTask: (context: MailboxContext, listId: string, taskId: string, input: TaskInput) =>
    call<TaskItem>('tasks:update', context, listId, taskId, input),
  setTaskStatus: (context: MailboxContext, listId: string, taskId: string, completed: boolean) =>
    call<TaskItem>('tasks:status', context, listId, taskId, completed),
  deleteTask: (context: MailboxContext, listId: string, taskId: string) =>
    call<void>('tasks:delete', context, listId, taskId),

  openExternal: async (url: string): Promise<void> => {
    let parsed: URL
    try {
      parsed = new URL(url)
    } catch {
      throw new Error('Invalid link.')
    }
    if (!['http:', 'https:', 'mailto:'].includes(parsed.protocol)) {
      throw new Error('Only web and mail links can be opened.')
    }
    await chrome.tabs.create({ url: parsed.toString() })
  }
}

export type CourierApi = typeof api

export function errorMessage(error: unknown): string {
  if (error instanceof Error && error.message) return error.message
  return String(error)
}
