/** Types shared between the extension's service worker and its app page. */

export type EmailAddress = {
  name: string
  address: string
}

/** Identifies the mailbox a request is scoped to. `mailbox` is '' for the signed-in user. */
export type MailboxContext = {
  accountId: string
  mailbox: string
}

export type SharedMailbox = {
  address: string
  displayName: string
}

/** An address the signed-in user may send as but does not necessarily read. */
export type SendAsIdentity = {
  address: string
  displayName: string
}

export type AccountConfig = {
  /** MSAL homeAccountId */
  id: string
  username: string
  displayName: string
  address: string
  tenantId: string
  sharedMailboxes: SharedMailbox[]
  sendAsIdentities: SendAsIdentity[]
}

/** A folder pinned to the favourites area at the top of the mail tree. */
export type FavouriteFolder = {
  /** `${accountId}|${mailbox}|${folderId}` */
  key: string
  accountId: string
  /** '' for the account's own mailbox. */
  mailbox: string
  folderId: string
  displayName: string
  wellKnown: string | null
}

/**
 * A one-click job on the open message: forward it, file it away, and/or call an http(s) endpoint with
 * the message's fields filled into the URL and POST body.
 */
export type QuickAction = {
  id: string
  name: string
  /** Addresses the message is forwarded to. Empty means no forward. */
  forwardTo: string[]
  /** Mailbox that owns `folderId`; '' is the account's own mailbox. */
  mailbox: string
  /** Destination folder, or null to leave the message where it is. */
  folderId: string | null
  folderName: string
  /** Endpoint to call, with `{{field}}` placeholders. Empty means no call. */
  url: string
  method: 'GET' | 'POST'
  /** POST body template, with `{{field}}` placeholders. Empty sends no body. */
  body: string
  /** One key — a letter or a digit — that runs the action while a message is open. '' for none. */
  shortcut: string
}

/** Reusable subject and body text, inserted into the composer. Body is HTML. */
export type MailTemplate = {
  id: string
  name: string
  subject: string
  body: string
}

export type QuickActionResult = {
  forwarded: boolean
  moved: boolean
  /** Whether the action's endpoint was called and answered with a 2xx. */
  called: boolean
}

export type AppConfig = {
  clientId: string
  tenant: string
  signature: string
  activeAccountId: string | null
  accounts: AccountConfig[]
  favourites: FavouriteFolder[]
  quickActions: QuickAction[]
  templates: MailTemplate[]
  signatures: SignatureSet
  /** Addresses — or whole domains as `@example.com` — whose remote images load without asking. */
  trustedSenders: string[]
}

export type SignatureMode = 'new' | 'reply' | 'forward'

/** One signature per composer mode. An empty string means that mode gets no signature. */
export type SignatureSet = Record<SignatureMode, string>

export type ConfigPatch = Partial<
  Pick<
    AppConfig,
    'clientId' | 'tenant' | 'signature' | 'signatures' | 'activeAccountId' | 'trustedSenders'
  >
>

export type MailFolder = {
  id: string
  displayName: string
  parentFolderId: string | null
  childFolderCount: number
  unreadItemCount: number
  totalItemCount: number
  depth: number
  wellKnown: string | null
}

export type MessageSummary = {
  id: string
  subject: string
  from: EmailAddress
  toRecipients: EmailAddress[]
  receivedDateTime: string
  isRead: boolean
  hasAttachments: boolean
  importance: 'low' | 'normal' | 'high'
  bodyPreview: string
  flagged: boolean
  webLink: string
  /** Groups every message of one exchange; used to show the conversation. */
  conversationId: string
  categories: string[]
  /** The folder holding the message. Empty when the request did not ask for it. */
  parentFolderId: string
  /** Display name of `parentFolderId`. Filled in for mailbox-wide search hits, which can come
   *  from any folder and so have to say where they live. */
  parentFolderName?: string
}

/** An entry from the mailbox's Outlook master category list. */
export type CategoryInfo = {
  displayName: string
  color: string
}

/** One raw internet header as Exchange stored it when the message arrived. */
export type MessageHeader = {
  name: string
  value: string
}

export type AttachmentInfo = {
  id: string
  name: string
  contentType: string
  size: number
  isInline: boolean
}

/**
 * One emoji reaction Outlook users left on a message. Microsoft Graph does not model reactions, so
 * these are read out of the message's Exchange extended properties; Courier can show them but has
 * no way to add one.
 */
export type MessageReaction = {
  /** Outlook's name for it: like, heart, celebrate, laugh, surprised or sad. */
  type: string
  emoji: string
  /** Display name of the person who reacted, as their mailbox reports it. */
  name: string
  address: string
  /** ISO timestamp of the reaction, or '' when Exchange left it out. */
  at: string
}

export type MessageDetail = MessageSummary & {
  ccRecipients: EmailAddress[]
  bccRecipients: EmailAddress[]
  sentDateTime: string | null
  bodyHtml: string
  internetMessageId: string
  attachments: AttachmentInfo[]
  reactions: MessageReaction[]
  /** The reaction this mailbox gave the message, as an emoji, or '' for none. */
  myReaction: string
}

export type Contact = {
  id: string
  displayName: string
  emailAddresses: EmailAddress[]
  companyName: string
  jobTitle: string
  mobilePhone: string
  businessPhones: string[]
}

/** One address offered while typing in the composer's To/Cc fields. */
export type RecipientSuggestion = {
  name: string
  address: string
}

/** Fields Courier can write back to the mailbox's contacts folder. */
export type ContactInput = {
  displayName: string
  emailAddresses: EmailAddress[]
  companyName: string
  jobTitle: string
  mobilePhone: string
  businessPhones: string[]
}

/** One Microsoft To Do list, as it appears in the Tasks view. */
export type TaskList = {
  id: string
  displayName: string
  /** Graph's wellknownListName: defaultList or flaggedEmails, else null. */
  wellKnown: string | null
}

export type TaskStatus = 'notStarted' | 'inProgress' | 'completed' | 'waitingOnOthers' | 'deferred'

export type TaskItem = {
  id: string
  /** The list the task belongs to; task ids are only unique within a list. */
  listId: string
  title: string
  status: TaskStatus
  importance: 'low' | 'normal' | 'high'
  /** Local calendar day the task is due (YYYY-MM-DD), or '' when it has none. */
  due: string
  notes: string
}

/** What the task editor writes back. */
export type TaskInput = {
  title: string
  /** YYYY-MM-DD, or '' to clear the due date. */
  due: string
  importance: 'low' | 'normal' | 'high'
  notes: string
}

export type Attendee = {
  name: string
  address: string
  type: string
  response: string
}

/** A calendar that can be shown in the month view: the mailbox's own, or one from a shared mailbox. */
export type CalendarSource = {
  /** Stable across reloads: mailbox + calendar id. */
  key: string
  calendarId: string
  /** '' for the signed-in account's own mailbox. */
  mailbox: string
  name: string
  /** Hex colour to render this calendar's events with. */
  color: string
  /** Owner of the calendar when it belongs to someone else, else ''. */
  owner: string
  isDefault: boolean
  canEdit: boolean
}

export type CalendarEvent = {
  id: string
  subject: string
  /** ISO 8601 in UTC */
  start: string
  /** ISO 8601 in UTC */
  end: string
  isAllDay: boolean
  location: string
  /**
   * Postal address from the event's location, as street, suburb, state and postcode — the part
   * Bookings and Outlook invitations keep out of the display name. '' when the event has none.
   */
  locationAddress: string
  /** Coordinates of the event's location when Graph has them; the map link prefers these. */
  locationPoint: { latitude: number; longitude: number } | null
  organizer: string
  showAs: string
  isOnlineMeeting: boolean
  webLink: string
  attendees: Attendee[]
  bodyPreview: string
  /** Set when the event came from a specific calendar in a multi-calendar view. */
  calendarKey?: string
}

export type EventInput = {
  subject: string
  /** ISO 8601 in UTC */
  start: string
  /** ISO 8601 in UTC */
  end: string
  isAllDay: boolean
  location: string
  bodyHtml: string
  attendees: string[]
}

/**
 * The fields of the list's advanced search. The background turns them into one KQL expression,
 * because `$search` is the only message query that accepts keywords together with date and
 * attachment restrictions.
 */
export type AdvancedSearch = {
  from: string
  to: string
  subject: string
  body: string
  /** YYYY-MM-DD from the form's date picker, or '' for no bound. */
  receivedAfter: string
  receivedBefore: string
  hasAttachments: boolean
  /** Folder the search is kept to; '' searches the whole mailbox. */
  folderId: string
}

export type MessageQuery = {
  folderId?: string
  search?: string
  /** Structured fields searched as KQL alongside the typed keywords. */
  advanced?: AdvancedSearch
  nextLink?: string
  top?: number
}

export type MessageListPage = {
  items: MessageSummary[]
  nextLink: string | null
}

export type ComposeMode = 'new' | 'reply' | 'replyAll' | 'forward'

export type OutgoingAttachment = {
  name: string
  contentType: string
  contentBytes: string
  size: number
}

/** Everything the composer collects; file contents are added by the page when it sends. */
export type ComposeRequest = {
  from: EmailAddress
  to: EmailAddress[]
  cc: EmailAddress[]
  bcc: EmailAddress[]
  subject: string
  bodyHtml: string
  /** Sanitized HTML of the message being replied to or forwarded. */
  quoteHtml: string
  mode: ComposeMode
  replyToId?: string
}

export type ComposePayload = ComposeRequest & {
  attachments: OutgoingAttachment[]
}

/** A draft the worker created or updated, plus the quoted thread Exchange generated for it. */
export type DraftSaveResult = {
  id: string
  /** HTML of the quote (reply/forward only). Later saves reuse it so the thread stays intact. */
  quote: string
}

/** A file too large for an inline attachment; its bytes travel through a Graph upload session. */
export type PendingAttachment = {
  name: string
  contentType: string
  size: number
}

export type ApiError = {
  message: string
  code?: string
}

export type ApiResult<T> = { ok: true; data: T } | { ok: false; error: ApiError }

export type SaveAttachmentResult = { path: string } | null
