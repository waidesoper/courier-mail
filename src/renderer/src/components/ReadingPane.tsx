import { useEffect, useMemo, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import type {
  AttachmentInfo,
  MailboxContext,
  MessageDetail,
  MessageHeader,
  MessageSummary,
  QuickAction,
  TaskList
} from '@shared/types'
import { api, errorMessage } from '../api'
import {
  displayName,
  formatBytes,
  formatFullDate,
  formatListDate,
  formatRecipientField,
  isForwarded,
  endpointLabel,
  isTrustedSender,
  looksLikeMissingPermission,
  sanitizeEmailHtml
} from '../utils'
import { messagePdf, pdfFileName } from '../pdf'
import { HtmlView } from './HtmlView'
import { Icon } from './Icons'
import { useToast } from './Toast'
import { Avatar, Modal, Spinner } from './ui'
import type { ComposeInit } from '../types'

type Props = {
  context: MailboxContext
  message: MessageDetail | null
  loading: boolean
  onCompose: (init: ComposeInit) => void
  /** Offered on a draft: hands it back to the composer to keep writing it. */
  onEditDraft?: (message: MessageDetail) => void
  onDelete: () => void
  onArchive: () => void
  onToggleFlag: () => void
  onMarkUnread: () => void
  onReportJunk: () => void
  onReportPhishing: () => void
  quickActions: QuickAction[]
  onRunQuickAction: (id: string) => void
  /** Senders whose remote images load without asking. */
  trustedSenders: string[]
  onTrustSender: (address: string) => void
  /** Lets the message list pick up a change made in this pane (categories, for instance). */
  onMessageChanged: () => void
  /** Address of the mailbox being read: the shared mailbox, or the signed-in account. */
  selfAddress: string
  /** Opens another message of the same conversation. */
  onOpenMessage: (id: string) => void
  /**
   * Tells the message list whether this conversation holds one of your messages: your latest
   * reply, and your latest forward (read from the subject prefix Outlook puts on a forward).
   */
  onThreadInfo: (info: {
    conversationId: string
    repliedAt: string | null
    forwardedAt: string | null
  }) => void
  /** Bumped after a send so a fresh reply appears in the conversation without reopening it. */
  refreshToken: number
}

/** Base64 travels through the worker, so a huge PDF would cost twice its size to show. */
const PDF_PREVIEW_MAX_BYTES = 40 * 1024 * 1024
/** Phone photos are usually a few megabytes; the lower cap keeps one preview well inside a message. */
const IMAGE_PREVIEW_MAX_BYTES = 25 * 1024 * 1024

const isPdfAttachment = (attachment: AttachmentInfo): boolean =>
  /^application\/pdf$/i.test(attachment.contentType) || /\.pdf$/i.test(attachment.name)

/** Only formats Chromium can draw in an <img>; anything else keeps the save-to-open route. */
const IMAGE_TYPE = /^image\/(?:png|jpe?g|gif|webp|bmp|avif|svg\+xml)$/i
const IMAGE_EXTENSION = /\.(?:png|jpe?g|gif|webp|bmp|avif|svg)$/i

const isImageAttachment = (attachment: AttachmentInfo): boolean =>
  IMAGE_TYPE.test(attachment.contentType) || IMAGE_EXTENSION.test(attachment.name)

/** Outlook's six reactions, which are the emoji an emoji reply can carry. */
const REACTION_REPLIES = [
  { type: 'like', emoji: '👍', label: 'Like' },
  { type: 'heart', emoji: '❤️', label: 'Love' },
  { type: 'celebrate', emoji: '🎉', label: 'Celebrate' },
  { type: 'laugh', emoji: '😆', label: 'Laugh' },
  { type: 'surprised', emoji: '😲', label: 'Surprised' },
  { type: 'sad', emoji: '😢', label: 'Sad' }
]

/** A reply to this message: RE: is added only when Outlook has not already put one there. */
const replySubject = (subject: string): string =>
  /^\s*re:/i.test(subject) ? subject : `RE: ${subject}`

/**
 * The document Courier hands to the print dialog: the open message and nothing else. It sits in
 * the page's body, hidden on screen, so the browser prints a page of its own instead of the app.
 */
function PrintSheet({ message }: { message: MessageDetail }) {
  const body = useMemo(() => sanitizeEmailHtml(message.bodyHtml), [message.bodyHtml])
  const cc = message.ccRecipients
  return (
    <div className="print-sheet">
      <h1 className="print-subject">{message.subject}</h1>
      <dl className="print-meta">
        <dt>From</dt>
        <dd>
          {displayName(message.from)} &lt;{message.from.address}&gt;
        </dd>
        <dt>To</dt>
        <dd>{formatRecipientField(message.toRecipients) || 'you'}</dd>
        {cc.length ? (
          <>
            <dt>Cc</dt>
            <dd>{formatRecipientField(cc)}</dd>
          </>
        ) : null}
        <dt>Date</dt>
        <dd>{formatFullDate(message.receivedDateTime)}</dd>
      </dl>
      <div className="print-body" dangerouslySetInnerHTML={{ __html: body }} />
      {message.attachments.length ? (
        <div className="print-attachments">
          <strong>Attachments</strong>
          <ul>
            {message.attachments.map((attachment) => (
              <li key={attachment.id}>
                {attachment.name} ({formatBytes(attachment.size)})
              </li>
            ))}
          </ul>
        </div>
      ) : null}
    </div>
  )
}

export function ReadingPane({
  context,
  message,
  loading,
  onCompose,
  onEditDraft,
  onDelete,
  onArchive,
  onToggleFlag,
  onMarkUnread,
  onReportJunk,
  onReportPhishing,
  quickActions,
  onRunQuickAction,
  onMessageChanged,
  trustedSenders,
  onTrustSender,
  selfAddress,
  onOpenMessage,
  onThreadInfo,
  refreshToken
}: Props) {
  const { push } = useToast()
  const [categories, setCategories] = useState<string[]>([])
  const [catOpen, setCatOpen] = useState(false)
  const [catOptions, setCatOptions] = useState<string[]>([])
  const [catSelected, setCatSelected] = useState<string[]>([])
  const [catInput, setCatInput] = useState('')
  const [savingCats, setSavingCats] = useState(false)
  const [thread, setThread] = useState<MessageSummary[]>([])
  const [threadOpen, setThreadOpen] = useState(true)
  /** The header details, folded away on request so the message body gets the room. */
  const [headOpen, setHeadOpen] = useState(true)
  const [threadLoading, setThreadLoading] = useState(false)
  const [threadError, setThreadError] = useState('')
  const [headers, setHeaders] = useState<MessageHeader[]>([])
  const [headersOpen, setHeadersOpen] = useState(false)
  const [headersLoaded, setHeadersLoaded] = useState(false)
  const [headersLoading, setHeadersLoading] = useState(false)
  const [headersError, setHeadersError] = useState('')
  const [taskOpen, setTaskOpen] = useState(false)
  const [taskTitle, setTaskTitle] = useState('')
  const [taskDue, setTaskDue] = useState('')
  const [taskNotes, setTaskNotes] = useState('')
  const [taskLists, setTaskLists] = useState<TaskList[]>([])
  const [taskListId, setTaskListId] = useState('')
  const [taskListsLoading, setTaskListsLoading] = useState(false)
  const [taskListsError, setTaskListsError] = useState('')
  const [taskError, setTaskError] = useState('')
  const [savingTask, setSavingTask] = useState(false)
  const [preview, setPreview] = useState<{ attachment: AttachmentInfo; url: string } | null>(null)
  const [previewLoading, setPreviewLoading] = useState('')
  /**
   * The message currently handed to the print dialog, kept so a refresh cannot swap it mid-print.
   * `at` makes every request a new value, so printing twice in a row still opens the dialog.
   */
  const [printing, setPrinting] = useState<{ message: MessageDetail; at: number } | null>(null)
  const requestPrint = (target: MessageDetail) => setPrinting({ message: target, at: Date.now() })
  const [pdfBusy, setPdfBusy] = useState(false)
  /** The emoji reply on its way out, so a second click cannot start a second message. */
  const [reacting, setReacting] = useState('')

  /** Writes the message to a PDF file and hands it to the browser's downloader. */
  const savePdf = async (target: MessageDetail) => {
    if (pdfBusy) return
    setPdfBusy(true)
    try {
      const url = URL.createObjectURL(messagePdf(target))
      const link = document.createElement('a')
      link.href = url
      link.download = pdfFileName(target)
      document.body.appendChild(link)
      link.click()
      link.remove()
      window.setTimeout(() => URL.revokeObjectURL(url), 60_000)
      push('PDF saved')
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setPdfBusy(false)
    }
  }
  /** The object URL currently loaned to the preview, so it can be released exactly once. */
  const previewUrl = useRef<string | null>(null)

  const closePreview = () => {
    if (previewUrl.current) {
      URL.revokeObjectURL(previewUrl.current)
      previewUrl.current = null
    }
    setPreview(null)
  }

  useEffect(() => {
    return () => {
      if (previewUrl.current) URL.revokeObjectURL(previewUrl.current)
    }
  }, [])

  useEffect(() => {
    if (!preview) return
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') closePreview()
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [preview])

  // The dialog snapshots the page the moment it opens, so the sheet is laid out a beat earlier.
  useEffect(() => {
    if (!printing) return
    const done = () => setPrinting(null)
    window.addEventListener('afterprint', done)
    const timer = window.setTimeout(() => window.print(), 60)
    return () => {
      window.clearTimeout(timer)
      window.removeEventListener('afterprint', done)
    }
  }, [printing])

  // Browser printing would capture the whole app; while a message is open it prints the message.
  useEffect(() => {
    if (!message) return
    const onKey = (event: KeyboardEvent) => {
      if (!(event.metaKey || event.ctrlKey) || event.key.toLowerCase() !== 'p') return
      // An open composer or dialog owns the window; printing it would capture the wrong thing.
      if (document.querySelector('.composer, .overlay')) return
      event.preventDefault()
      requestPrint(message)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [message])

  useEffect(() => {
    setCategories(message?.categories ?? [])
    setCatOpen(false)
    setHeaders([])
    setHeadersLoaded(false)
    setHeadersOpen(false)
    setHeadersError('')
    setTaskOpen(false)
    closePreview()
  }, [message?.id, message?.categories])

  /**
   * The whole conversation behind the open message. Exchange has no reply flag on a message, so
   * "has this been replied to" is answered by looking for messages from this mailbox in the thread.
   */
  useEffect(() => {
    const conversationId = message?.conversationId ?? ''
    if (!conversationId) {
      setThread([])
      setThreadError('')
      setThreadLoading(false)
      return
    }
    let alive = true
    setThreadLoading(true)
    setThreadError('')
    api
      .thread(context, conversationId)
      .then((items) => {
        if (!alive) return
        setThread(items)
        const own = items.filter(
          (item) => item.from.address.trim().toLowerCase() === selfAddress.trim().toLowerCase()
        )
        const ownForwards = own.filter((item) => isForwarded(item.subject))
        // A forward is your message too, but it is not a reply: only non-forward messages count.
        const ownReplies = own.filter((item) => !isForwarded(item.subject))
        onThreadInfo({
          conversationId,
          repliedAt: ownReplies.length ? ownReplies[ownReplies.length - 1]!.receivedDateTime : null,
          forwardedAt: ownForwards.length
            ? ownForwards[ownForwards.length - 1]!.receivedDateTime
            : null
        })
      })
      .catch((error) => {
        if (!alive) return
        setThread([])
        setThreadError(errorMessage(error))
      })
      .finally(() => {
        if (alive) setThreadLoading(false)
      })
    return () => {
      alive = false
    }
  }, [context, message?.conversationId, selfAddress, refreshToken, onThreadInfo])

  const openCategories = async () => {
    setCatSelected(categories)
    setCatInput('')
    setCatOpen(true)
    if (!catOptions.length) {
      try {
        const list = await api.listCategories(context)
        setCatOptions(list.map((item) => item.displayName))
      } catch {
        // Suggestions are optional: typing a name still works without the master category list.
      }
    }
  }

  const addCategoryName = () => {
    const name = catInput.trim()
    if (!name) return
    setCatSelected((current) => (current.includes(name) ? current : [...current, name]))
    setCatOptions((current) =>
      current.includes(name) ? current : [...current, name].sort((a, b) => a.localeCompare(b))
    )
    setCatInput('')
  }

  const toggleCategory = (name: string) => {
    setCatSelected((current) =>
      current.includes(name) ? current.filter((item) => item !== name) : [...current, name]
    )
  }

  const applyCategories = async () => {
    if (!message) return
    setSavingCats(true)
    try {
      const saved = await api.setMessageCategories(context, message.id, catSelected)
      setCategories(saved)
      setCatOpen(false)
      onMessageChanged()
      push(saved.length ? 'Categories updated' : 'Categories cleared')
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setSavingCats(false)
    }
  }

  /**
   * Outlook reactions cannot be written through Microsoft Graph, so the closest a third-party
   * client gets is the fallback Outlook itself uses for recipients outside Exchange Online: an
   * email carrying nothing but the emoji. It goes to everyone a reaction would have notified.
   */
  const sendReaction = async (emoji: string, type: string) => {
    if (!message || reacting || !message.from.address) return
    setReacting(type)
    try {
      const skip = new Set([
        message.from.address.trim().toLowerCase(),
        selfAddress.trim().toLowerCase()
      ])
      const seen = new Set<string>()
      const cc = [...message.toRecipients, ...message.ccRecipients].filter((recipient) => {
        const key = recipient.address.trim().toLowerCase()
        if (!key || skip.has(key) || seen.has(key)) return false
        seen.add(key)
        return true
      })
      await api.send(context, {
        from: { address: selfAddress, name: '' },
        to: [{ name: '', address: message.from.address }],
        cc,
        bcc: [],
        subject: replySubject(message.subject),
        bodyHtml: `<p style="font-size:22px;margin:0">${emoji}</p>`,
        quoteHtml: '',
        mode: 'reply',
        replyToId: message.id
      })
      push(`Sent ${emoji} to ${displayName(message.from)}`)
      onMessageChanged()
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setReacting('')
    }
  }

  /**
   * Headers are fetched only when asked for: most reads never need them, and Graph only exposes
   * them on a single message. Once read they stay cached for this message.
   */
  const toggleHeaders = async () => {
    if (headersOpen) {
      setHeadersOpen(false)
      return
    }
    setHeadersOpen(true)
    if (!message || headersLoaded) return
    setHeadersLoading(true)
    setHeadersError('')
    try {
      setHeaders(await api.messageHeaders(context, message.id))
      setHeadersLoaded(true)
    } catch (error) {
      setHeadersError(errorMessage(error))
    } finally {
      setHeadersLoading(false)
    }
  }

  const copyHeaders = async () => {
    const text = headers.map((header) => `${header.name}: ${header.value}`).join('\n')
    try {
      await navigator.clipboard.writeText(text)
      push('Headers copied')
    } catch {
      push('Could not copy the headers', 'error')
    }
  }

  /**
   * Opens the "turn this message into a task" dialog, pre-filled with what the message already
   * says. To Do lists belong to the signed-in account, so they are loaded the first time only.
   */
  const openTaskDialog = (item: MessageDetail) => {
    const lines = [
      `${displayName(item.from)} <${item.from.address}>`,
      formatFullDate(item.receivedDateTime),
      item.webLink ? `Open in Outlook: ${item.webLink}` : '',
      item.bodyPreview ? `\n${item.bodyPreview}` : ''
    ].filter(Boolean)
    setTaskTitle(item.subject.trim() || 'Follow up on this message')
    setTaskDue('')
    setTaskNotes(lines.join('\n'))
    setTaskError('')
    setTaskOpen(true)
    if (taskLists.length || taskListsLoading) return
    setTaskListsLoading(true)
    setTaskListsError('')
    api
      .taskLists(context)
      .then((lists) => {
        setTaskLists(lists)
        setTaskListId(
          (current) =>
            current ||
            lists.find((list) => list.wellKnown === 'defaultList')?.id ||
            lists[0]?.id ||
            ''
        )
      })
      .catch((error) => setTaskListsError(errorMessage(error)))
      .finally(() => setTaskListsLoading(false))
  }

  const saveTask = async () => {
    const title = taskTitle.trim()
    if (!title) {
      setTaskError('Give the task a title.')
      return
    }
    if (!taskListId) {
      setTaskError('Pick a task list.')
      return
    }
    setTaskError('')
    setSavingTask(true)
    try {
      const saved = await api.createTask(context, taskListId, {
        title,
        due: taskDue,
        importance: 'normal',
        notes: taskNotes.trim()
      })
      setTaskOpen(false)
      const listName = taskLists.find((list) => list.id === saved.listId)?.displayName ?? 'Tasks'
      push(`Task added to ${listName}`)
    } catch (error) {
      setTaskError(errorMessage(error))
    } finally {
      setSavingTask(false)
    }
  }

  const saveAttachment = async (attachment: AttachmentInfo) => {
    if (!message) return
    try {
      const result = await api.saveAttachment(context, message.id, attachment.id)
      if (result) push(`Saved to ${result.path}`)
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  /**
   * A PDF or photo opens in the viewer; every other file keeps going straight to the browser's
   * downloader, since Courier has no reliable renderer for it.
   */
  const openAttachment = async (attachment: AttachmentInfo) => {
    if (!message) return
    const pdf = isPdfAttachment(attachment)
    const image = isImageAttachment(attachment)
    if (!pdf && !image) {
      await saveAttachment(attachment)
      return
    }
    if (attachment.size > (pdf ? PDF_PREVIEW_MAX_BYTES : IMAGE_PREVIEW_MAX_BYTES)) {
      push('That attachment is too large to preview here — save it to open it.', 'error')
      return
    }
    setPreviewLoading(attachment.id)
    try {
      const result = await api.attachmentPreview(context, message.id, attachment.id)
      if (previewUrl.current) URL.revokeObjectURL(previewUrl.current)
      previewUrl.current = result.url
      setPreview({ attachment, url: result.url })
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setPreviewLoading('')
    }
  }

  if (loading && !message) {
    return (
      <section className="reading">
        <Spinner label="Loading message…" />
      </section>
    )
  }

  if (!message) {
    return (
      <section className="reading">
        <div className="empty-state">
          <Icon name="mail" size={34} />
          <strong>No message selected</strong>
          <span>Pick a message from the list to read it here.</span>
        </div>
      </section>
    )
  }

  const recipients = [...message.toRecipients, ...message.ccRecipients]
  const self = selfAddress.trim().toLowerCase()
  const fromSelf = (item: MessageSummary): boolean => item.from.address.trim().toLowerCase() === self
  const openIsFromSelf = fromSelf(message)
  const openTime = new Date(message.receivedDateTime).getTime()
  const sentAfter = thread.filter(
    (item) => item.id !== message.id && fromSelf(item) && new Date(item.receivedDateTime).getTime() > openTime
  )
  // Forwarding is not replying: a forwarded copy of this message must not read "You replied".
  const repliesAfter = sentAfter.filter((item) => !isForwarded(item.subject))
  const forwardsAfter = sentAfter.filter((item) => isForwarded(item.subject))
  const repliedAt = repliesAfter.length ? repliesAfter[repliesAfter.length - 1]!.receivedDateTime : ''
  const forwardedAt = forwardsAfter.length ? forwardsAfter[forwardsAfter.length - 1]!.receivedDateTime : ''

  // Outlook's reactions, one chip per emoji, with everyone who used it in the tooltip. Graph only
  // exposes them for reading, so this shows what other Outlook users left rather than an input.
  const reactionGroups: Array<{ type: string; emoji: string; names: string[]; mine: boolean }> = []
  for (const reaction of message.reactions) {
    let group = reactionGroups.find((item) => item.type === reaction.type)
    if (!group) {
      group = { type: reaction.type, emoji: reaction.emoji, names: [], mine: false }
      reactionGroups.push(group)
    }
    group.names.push(reaction.name || reaction.address || 'Someone')
    if (self && reaction.address.trim().toLowerCase() === self) group.mine = true
  }
  // Reactions kept only in Exchange's compact summary still tell us this mailbox reacted.
  if (message.myReaction && !reactionGroups.some((group) => group.mine)) {
    reactionGroups.push({ type: 'you', emoji: message.myReaction, names: ['You'], mine: true })
  }
  reactionGroups.sort((a, b) => b.names.length - a.names.length)

  return (
    <section className="reading">
      <header className={`reading-head ${headOpen ? '' : 'collapsed'}`}>
        <div className="reading-toolbar">
          <button
            type="button"
            className="btn small"
            title="Reply (R)"
            onClick={() => onCompose({ mode: 'reply', message })}
          >
            <Icon name="reply" size={15} /> Reply
          </button>
          <button
            type="button"
            className="btn small"
            title="Reply all (Shift+R)"
            onClick={() => onCompose({ mode: 'replyAll', message })}
          >
            <Icon name="replyAll" size={15} /> Reply all
          </button>
          <button
            type="button"
            className="btn small"
            title="Forward (F)"
            onClick={() => onCompose({ mode: 'forward', message })}
          >
            <Icon name="forward" size={15} /> Forward
          </button>
          {onEditDraft || !message.from.address ? null : (
            <details className="quick-wrap">
              <summary
                className="btn small"
                title="Send the emoji as a reply — Exchange has no Graph API for posting a reaction"
              >
                <Icon name="smile" size={15} /> React
              </summary>
              <div className="quick-menu react-menu">
                <div className="quick-menu-head">Reply with an emoji</div>
                <div className="react-row">
                  {REACTION_REPLIES.map((reaction) => (
                    <button
                      key={reaction.type}
                      type="button"
                      className="react-choice"
                      title={`${reaction.label} — replies to everyone on this message`}
                      aria-label={reaction.label}
                      disabled={!!reacting}
                      onClick={(event) => {
                        event.currentTarget.closest('details')?.removeAttribute('open')
                        void sendReaction(reaction.emoji, reaction.type)
                      }}
                    >
                      {reaction.emoji}
                    </button>
                  ))}
                </div>
                <div className="react-hint">
                  Sent as a reply to {displayName(message.from)} and everyone else on it: Outlook
                  reactions have no Microsoft Graph API.
                </div>
              </div>
            </details>
          )}
          {onEditDraft ? (
            <button
              type="button"
              className="btn small primary"
              title="Continue writing this draft"
              onClick={() => onEditDraft(message)}
            >
              <Icon name="pencil" size={15} /> Edit draft
            </button>
          ) : null}
          <button
            type="button"
            className="btn small"
            title="Create a task from this message"
            onClick={() => openTaskDialog(message)}
          >
            <Icon name="tasks" size={15} /> Create task
          </button>
          {quickActions.length ? (
            <details
              className="quick-wrap"
              onBlur={(event) => {
                if (!event.currentTarget.contains(event.relatedTarget as Node | null)) {
                  event.currentTarget.removeAttribute('open')
                }
              }}
            >
              <summary className="icon-btn quick-trigger" title="Quick actions" aria-label="Quick actions">
                <Icon name="bolt" size={16} />
              </summary>
              <div className="quick-menu" role="menu">
                <div className="quick-menu-head">Quick actions</div>
                {quickActions.map((action) => (
                  <button
                    key={action.id}
                    type="button"
                    role="menuitem"
                    className="quick-item"
                    title={action.shortcut ? `${action.name} (${action.shortcut.toUpperCase()})` : action.name}
                    onClick={(event) => {
                      event.currentTarget.closest('details')?.removeAttribute('open')
                      onRunQuickAction(action.id)
                    }}
                  >
                    <span className="quick-item-line">
                      <span>{action.name}</span>
                      {action.shortcut ? (
                        <kbd className="quick-key">{action.shortcut.toUpperCase()}</kbd>
                      ) : null}
                    </span>
                    <span className="hint">
                      {[
                        action.forwardTo.length ? `forward to ${action.forwardTo.join(', ')}` : '',
                        action.folderId ? `move to ${action.folderName || 'folder'}` : '',
                        action.url ? endpointLabel(action.method, action.url) : ''
                      ]
                        .filter(Boolean)
                        .join(' · ')}
                    </span>
                  </button>
                ))}
              </div>
            </details>
          ) : null}
          <button
            type="button"
            className={`icon-btn ${categories.length ? 'active' : ''}`}
            onClick={() => void openCategories()}
            title={categories.length ? `Categories: ${categories.join(', ')}` : 'Add categories'}
            aria-label="Categories"
          >
            <Icon name="tag" size={16} />
          </button>
          <div className="spacer" />
          <button
            type="button"
            className={`icon-btn ${message.flagged ? 'active' : ''}`}
            onClick={onToggleFlag}
            title={message.flagged ? 'Remove flag' : 'Flag message'}
            aria-label="Flag message"
          >
            <Icon name="flag" size={16} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={onMarkUnread}
            title="Mark as unread"
            aria-label="Mark as unread"
          >
            <Icon name="mail" size={16} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={onReportJunk}
            title="Report junk — moves the message to Junk Email"
            aria-label="Report junk"
          >
            <Icon name="junk" size={16} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={onReportPhishing}
            title="Report phishing — moves the message to Junk Email"
            aria-label="Report phishing"
          >
            <Icon name="phishing" size={16} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={onArchive}
            title="Archive"
            aria-label="Archive"
          >
            <Icon name="archive" size={16} />
          </button>
          <button type="button" className="icon-btn" onClick={onDelete} title="Delete" aria-label="Delete">
            <Icon name="trash" size={16} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={() => requestPrint(message)}
            title="Print this message (Ctrl+P)"
            aria-label="Print this message"
          >
            <Icon name="print" size={16} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={() => void savePdf(message)}
            disabled={pdfBusy}
            title="Save this message as a PDF"
            aria-label="Save this message as a PDF"
          >
            <Icon name="download" size={16} />
          </button>
          {message.webLink ? (
            <button
              type="button"
              className="icon-btn"
              onClick={() => api.openExternal(message.webLink).catch(() => undefined)}
              title="Open in Outlook on the web"
              aria-label="Open in Outlook on the web"
            >
              <Icon name="external" size={16} />
            </button>
          ) : null}
          <button
            type="button"
            className="icon-btn head-toggle"
            onClick={() => setHeadOpen((open) => !open)}
            aria-expanded={headOpen}
            title={headOpen ? 'Collapse the message details' : 'Expand the message details'}
            aria-label={headOpen ? 'Collapse the message details' : 'Expand the message details'}
          >
            <Icon name="chevronDown" size={16} className="chevron" />
          </button>
        </div>

        {headOpen ? null : (
          <div className="reading-compact">
            <span className="reading-compact-subject" title={message.subject}>
              {message.subject}
            </span>
            <span className="reading-compact-from">{displayName(message.from)}</span>
            <span className="reading-compact-time">{formatListDate(message.receivedDateTime)}</span>
          </div>
        )}

        <div className="reading-head-body">
          <div className="reading-head-main">
            <h1 className="reading-subject">
              {message.subject}
              {message.importance === 'high' ? (
                <span className="tag" style={{ marginLeft: 8 }}>
                  High importance
                </span>
              ) : null}
            </h1>

            <div className="category-bar">
          {categories.length ? (
            categories.map((name) => (
              <span className="category-chip" key={name}>
                {name}
              </span>
            ))
          ) : (
            <span className="hint">No categories</span>
          )}
          <button type="button" className="btn small ghost" onClick={() => void openCategories()}>
            {categories.length ? 'Edit' : 'Add'}
          </button>
        </div>

            {catOpen ? (
              <div className="category-editor">
                <div className="row wrap" style={{ gap: 6 }}>
                  {[...new Set([...catOptions, ...categories, ...catSelected])]
                    .sort((a, b) => a.localeCompare(b))
                    .map((name) => (
                      <button
                        key={name}
                        type="button"
                        className={`category-chip ${catSelected.includes(name) ? 'on' : ''}`}
                        onClick={() => toggleCategory(name)}
                      >
                        {catSelected.includes(name) ? '✓ ' : ''}
                        {name}
                      </button>
                    ))}
                  {!catOptions.length && !categories.length && !catSelected.length ? (
                    <span className="hint">No saved categories found — type a name below.</span>
                  ) : null}
                </div>
                <div className="row wrap" style={{ gap: 6, marginTop: 8 }}>
                  <input
                    className="input"
                    style={{ flex: 1, minWidth: 160 }}
                    placeholder="Category name"
                    value={catInput}
                    onChange={(event) => setCatInput(event.target.value)}
                    onKeyDown={(event) => {
                      if (event.key === 'Enter') {
                        event.preventDefault()
                        addCategoryName()
                      }
                    }}
                  />
                  <button type="button" className="btn small" onClick={addCategoryName}>
                    Add
                  </button>
                  <div className="spacer" />
                  <button type="button" className="btn small ghost" onClick={() => setCatSelected([])}>
                    Clear all
                  </button>
                  <button type="button" className="btn small ghost" onClick={() => setCatOpen(false)}>
                    Cancel
                  </button>
                  <button
                    type="button"
                    className="btn small primary"
                    onClick={() => void applyCategories()}
                    disabled={savingCats}
                  >
                    {savingCats ? 'Saving…' : 'Apply'}
                  </button>
                </div>
              </div>
            ) : null}

            <div className="reading-meta">
              <Avatar name={displayName(message.from)} size={38} />
              <div className="reading-meta-text">
                <div className="row" style={{ gap: 8 }}>
                  <span className="reading-from">{displayName(message.from)}</span>
                  {message.flagged ? <span className="tag flag">Flagged</span> : null}
                  {message.hasAttachments ? <Icon name="paperclip" size={14} /> : null}
                </div>
                <div className="reading-address">{message.from.address}</div>
                <div className="reading-to">
                  To:{' '}
                  {recipients.length
                    ? recipients.map((item, index) => (
                        <span key={`${item.address}:${index}`} title={item.address}>
                          {displayName(item)}
                          {index < recipients.length - 1 ? ', ' : ''}
                        </span>
                      ))
                    : 'you'}
                </div>
                <div className="hint" style={{ marginTop: 4 }}>
                  {formatFullDate(message.receivedDateTime)}
                  <button
                    type="button"
                    className="header-toggle"
                    aria-expanded={headersOpen}
                    onClick={() => void toggleHeaders()}
                  >
                    {headersOpen ? 'Hide headers' : 'View headers'}
                  </button>
                </div>
              </div>
            </div>

            {reactionGroups.length ? (
              <div className="reaction-bar">
                <span
                  className="reaction-label"
                  title="Reactions other Outlook users left on this message. Outlook keeps them out of Microsoft Graph's write API, so they can only be read here."
                >
                  Reactions
                </span>
                {reactionGroups.map((group) => (
                  <span
                    key={group.type}
                    className={`reaction-chip ${group.mine ? 'mine' : ''}`}
                    title={`${group.names.join(', ')} reacted with ${group.emoji}`}
                  >
                    <span className="reaction-emoji">{group.emoji}</span>
                    <span className="reaction-count">{group.names.length}</span>
                  </span>
                ))}
              </div>
            ) : null}

            <div className="thread-bar">
              <button
                type="button"
                className="thread-toggle"
                aria-expanded={threadOpen}
                onClick={() => setThreadOpen((open) => !open)}
                title={threadOpen ? 'Hide the conversation' : 'Show the conversation'}
              >
                <Icon name="reply" size={14} />
                <span>
                  {threadLoading
                    ? 'Loading conversation…'
                    : thread.length > 1
                      ? `${thread.length} messages in this conversation`
                      : 'Conversation'}
                </span>
                <Icon name="chevronDown" size={12} className="chevron" />
              </button>
              {threadError ? (
                <span className="tag quiet" title={threadError}>
                  Conversation unavailable
                </span>
              ) : repliedAt ? (
                <span className="tag reply" title={`Your latest reply: ${formatFullDate(repliedAt)}`}>
                  <Icon name="check" size={11} /> You replied {formatListDate(repliedAt)}
                </span>
              ) : forwardedAt ? (
                <span className="tag quiet" title={`Your latest forward: ${formatFullDate(forwardedAt)}`}>
                  <Icon name="forward" size={11} /> You forwarded {formatListDate(forwardedAt)}
                </span>
              ) : openIsFromSelf ? (
                <span className="tag quiet">Sent by you</span>
              ) : (
                <span className="tag quiet">No reply from you</span>
              )}
            </div>
          </div>

          {threadOpen && (thread.length > 1 || threadError) ? (
            <div className="thread-panel side">
              {threadError ? <div className="thread-hint">{threadError}</div> : null}
              {thread.map((entry) => {
                const current = entry.id === message.id
                const mine = fromSelf(entry)
                return (
                  <button
                    key={entry.id}
                    type="button"
                    className={`thread-item ${current ? 'current' : ''}`}
                    onClick={() => {
                      if (!current) onOpenMessage(entry.id)
                    }}
                    title={current ? 'This message is open' : `Open ${entry.subject}`}
                  >
                    <span className="thread-item-head">
                      <span className="thread-item-from" title={entry.from.address}>
                        {mine ? 'You' : displayName(entry.from)}
                      </span>
                      {current ? (
                        <span className="tag">Open</span>
                      ) : entry.isRead ? null : (
                        <span className="tag">Unread</span>
                      )}
                      <span className="hint">{formatListDate(entry.receivedDateTime)}</span>
                    </span>
                    <span className="thread-item-subject">{entry.subject}</span>
                    <span className="thread-item-preview">{entry.bodyPreview}</span>
                  </button>
                )
              })}
            </div>
          ) : null}
        </div>
      </header>

      {headersOpen ? (
        <div className="headers-panel">
          <div className="headers-panel-head">
            <strong>Message headers</strong>
            <span className="hint">
              {headersLoading
                ? 'loading…'
                : headers.length
                  ? `${headers.length} headers`
                  : 'raw internet headers'}
            </span>
            <div className="spacer" />
            <button
              type="button"
              className="btn small ghost"
              onClick={() => void copyHeaders()}
              disabled={!headers.length}
            >
              Copy all
            </button>
            <button type="button" className="btn small ghost" onClick={() => setHeadersOpen(false)}>
              Close
            </button>
          </div>
          {headersLoading ? (
            <Spinner label="Loading headers…" />
          ) : headersError ? (
            <div className="headers-empty">{headersError}</div>
          ) : headers.length ? (
            <dl className="headers-list">
              {headers.map((header, index) => (
                <div className="header-row" key={`${header.name}-${index}`}>
                  <dt>{header.name}</dt>
                  <dd>{header.value}</dd>
                </div>
              ))}
            </dl>
          ) : (
            <div className="headers-empty">
              Exchange has not stored internet headers for this message.
            </div>
          )}
        </div>
      ) : null}

      {message.attachments.length ? (
        <div className="reading-attachments">
          {message.attachments.map((attachment) => {
            const pdf = isPdfAttachment(attachment)
            const image = isImageAttachment(attachment)
            const busy = previewLoading === attachment.id
            return (
              <button
                key={attachment.id}
                type="button"
                className="attachment"
                onClick={() => void openAttachment(attachment)}
                title={pdf || image ? `Preview ${attachment.name}` : `Save ${attachment.name}`}
                disabled={busy}
              >
                <Icon name={image ? 'image' : 'paperclip'} size={14} />
                <span>
                  {attachment.name}
                  <span className="hint"> · {formatBytes(attachment.size)}</span>
                </span>
                <Icon name={pdf || image ? 'eye' : 'download'} size={14} />
              </button>
            )
          })}
        </div>
      ) : null}

      <div className="reading-body">
        <HtmlView
          html={message.bodyHtml}
          trusted={isTrustedSender(message.from.address, trustedSenders)}
          onTrustSender={() => onTrustSender(message.from.address)}
        />
      </div>

      {printing ? createPortal(<PrintSheet message={printing.message} />, document.body) : null}

      {preview ? (
        <div
          className="overlay preview-overlay"
          role="dialog"
          aria-modal="true"
          aria-label={`Preview of ${preview.attachment.name}`}
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) closePreview()
          }}
        >
          <div className="preview-shell">
            <div className="composer-head">
              <Icon name="paperclip" size={15} />
              <strong className="preview-title">{preview.attachment.name}</strong>
              <span className="hint">{formatBytes(preview.attachment.size)}</span>
              <div className="spacer" />
              <button
                type="button"
                className="btn small"
                onClick={() => void saveAttachment(preview.attachment)}
                title={`Save ${preview.attachment.name}`}
              >
                <Icon name="download" size={14} /> Save
              </button>
              <button type="button" className="icon-btn" onClick={closePreview} aria-label="Close preview">
                <Icon name="close" size={16} />
              </button>
            </div>
            <div className="preview-body">
              {isImageAttachment(preview.attachment) ? (
                <img
                  className="preview-image"
                  src={preview.url}
                  alt={preview.attachment.name}
                  title={preview.attachment.name}
                />
              ) : (
                <iframe
                  className="preview-frame"
                  src={preview.url}
                  title={preview.attachment.name}
                />
              )}
            </div>
          </div>
        </div>
      ) : null}

      {taskOpen ? (
        <Modal
          title="Create task"
          onClose={() => setTaskOpen(false)}
          footer={
            <>
              <div className="spacer" />
              <button type="button" className="btn ghost" onClick={() => setTaskOpen(false)}>
                Cancel
              </button>
              <button
                type="button"
                className="btn primary"
                onClick={() => void saveTask()}
                disabled={savingTask || taskListsLoading || !taskListId}
              >
                {savingTask ? 'Adding…' : 'Add task'}
              </button>
            </>
          }
        >
          <div
            style={{ padding: '14px 18px 18px' }}
            onKeyDown={(event) => {
              if (
                event.key === 'Enter' &&
                !savingTask &&
                (event.target as HTMLElement).tagName !== 'TEXTAREA'
              ) {
                event.preventDefault()
                void saveTask()
              }
            }}
          >
            <div className="field-stack">
              <label>
                Title
                <input
                  className="input"
                  value={taskTitle}
                  autoFocus
                  placeholder="What needs doing?"
                  onChange={(event) => setTaskTitle(event.target.value)}
                />
              </label>
              <div className="row wrap" style={{ gap: 10 }}>
                <label style={{ width: 200 }}>
                  List
                  <select
                    className="input"
                    value={taskListId}
                    onChange={(event) => setTaskListId(event.target.value)}
                    disabled={taskListsLoading || !taskLists.length}
                  >
                    {taskLists.map((list) => (
                      <option key={list.id} value={list.id}>
                        {list.displayName}
                      </option>
                    ))}
                    {!taskLists.length ? <option value="">Loading…</option> : null}
                  </select>
                </label>
                <label style={{ width: 160 }}>
                  Due
                  <input
                    className="input"
                    type="date"
                    value={taskDue}
                    onChange={(event) => setTaskDue(event.target.value)}
                  />
                </label>
              </div>
              <label>
                Notes
                <textarea
                  className="input"
                  rows={5}
                  value={taskNotes}
                  onChange={(event) => setTaskNotes(event.target.value)}
                />
              </label>
              <div className="hint">
                Tasks live in Microsoft To Do, in your own account. The message's sender, date and a
                link back to it are copied into the notes.
              </div>
            </div>
            {taskListsError ? (
              <div className="error-box" style={{ marginTop: 12 }}>
                {taskListsError}
                {looksLikeMissingPermission(taskListsError) ? (
                  <div className="hint" style={{ marginTop: 8 }}>
                    Tasks need the <span className="mono">Tasks.ReadWrite</span> permission. If you
                    signed in before it was added, sign out and sign in again from Settings.
                  </div>
                ) : null}
              </div>
            ) : null}
            {taskError ? (
              <div className="error-box" style={{ marginTop: 12 }}>
                {taskError}
              </div>
            ) : null}
          </div>
        </Modal>
      ) : null}
    </section>
  )
}
