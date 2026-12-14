import {
  useEffect,
  useRef,
  useState,
  type DragEvent as ReactDragEvent,
  type KeyboardEvent as ReactKeyboardEvent
} from 'react'
import type {
  AccountConfig,
  AttachmentInfo,
  ComposeMode,
  ComposeRequest,
  EmailAddress,
  MailboxContext,
  MailTemplate,
  RecipientSuggestion,
  SignatureSet
} from '@shared/types'
import {
  api,
  DraftSaveError,
  errorMessage,
  MAX_ATTACHMENT_TOTAL,
  type PickedAttachment
} from '../api'
import type { ComposeInit, Identity, RecipientState } from '../types'
import {
  applyTemplateTokens,
  displayName,
  escapeHtml,
  firstWord,
  formatBytes,
  parseRecipients,
  sanitizeEmailHtml,
  signatureToHtml,
  type TemplateValues
} from '../utils'
import { EmojiPicker } from './EmojiPicker'
import { Icon } from './Icons'
import { RecipientField } from './RecipientField'
import { useToast } from './Toast'


type Props = {
  context: MailboxContext
  account: AccountConfig
  identities: Identity[]
  signatures: SignatureSet
  templates: MailTemplate[]
  initial: ComposeInit
  onClose: () => void
  onSent: () => void
  /** Tells the message list a draft was saved or thrown away, so Drafts stays current. */
  onDraftChange: () => void
}

function prefixed(subject: string, prefix: string): string {
  const stripped = subject.replace(/^\s*(re|fw|fwd)\s*:\s*/i, '')
  return `${prefix}${stripped}`
}

/** Fills in https:// for a bare host, and rejects anything that is not a web or mail address. */
function formatUrl(raw: string, allowMail = false): string {
  const value = raw.trim()
  if (!value) return ''
  if (/^https?:\/\//i.test(value)) return value
  if (allowMail && /^mailto:/i.test(value)) return value
  if (allowMail && /^[^\s@/]+@[^\s@/]+$/.test(value)) return `mailto:${value}`
  // Anything else with a scheme (javascript:, data:, …) is not a link we will insert.
  if (/^[a-z][a-z0-9+.-]*:/i.test(value)) return ''
  return `https://${value}`
}

/** Places the caret in the first line of the body, which sits above the signature. */
function caretToStart(element: HTMLElement): void {
  const line = element.firstElementChild ?? element
  const range = document.createRange()
  range.selectNodeContents(line)
  range.collapse(true)
  const selection = window.getSelection()
  if (!selection) return
  selection.removeAllRanges()
  selection.addRange(range)
}

/** Places the caret at the end of the first line, after text a mailto: link supplied. */
function caretToEnd(element: HTMLElement): void {
  const line = element.firstElementChild ?? element
  const range = document.createRange()
  range.selectNodeContents(line)
  range.collapse(false)
  const selection = window.getSelection()
  if (!selection) return
  selection.removeAllRanges()
  selection.addRange(range)
}

const chip = (address: string): EmailAddress => ({ name: '', address })

function initialRecipients(
  initial: ComposeInit,
  account: AccountConfig
): { to: EmailAddress[]; cc: EmailAddress[]; bcc: EmailAddress[] } {
  if (initial.draft) {
    return {
      to: initial.draft.toRecipients,
      cc: initial.draft.ccRecipients,
      bcc: initial.draft.bccRecipients
    }
  }
  const message = initial.message
  if (!message || initial.mode === 'new') {
    // A mailto: link can name recipients for every field; a plain new message usually has none.
    return {
      to: (initial.to ?? []).map(chip),
      cc: (initial.cc ?? []).map(chip),
      bcc: (initial.bcc ?? []).map(chip)
    }
  }
  if (initial.mode === 'reply') {
    return { to: [message.from], cc: [], bcc: [] }
  }
  if (initial.mode === 'replyAll') {
    const skip = new Set([message.from.address.toLowerCase(), account.address.toLowerCase()])
    const seen = new Set<string>()
    const cc = [...message.toRecipients, ...message.ccRecipients].filter((recipient) => {
      const key = recipient.address.trim().toLowerCase()
      if (!key || skip.has(key) || seen.has(key)) return false
      seen.add(key)
      return true
    })
    return { to: [message.from], cc, bcc: [] }
  }
  return { to: [], cc: [], bcc: [] }
}

export function Composer({
  context,
  account,
  identities,
  signatures,
  templates,
  initial,
  onClose,
  onSent,
  onDraftChange
}: Props) {
  const { push } = useToast()
  const owner = context.mailbox || account.address
  const defaultFrom = identities.find((identity) => identity.address.toLowerCase() === owner.toLowerCase()) ?? identities[0]
  const openedDraft = initial.draft
  const [from, setFrom] = useState(() => {
    const saved = openedDraft?.from.address.trim().toLowerCase() ?? ''
    const match = identities.find((identity) => identity.address.toLowerCase() === saved)
    return match?.address ?? defaultFrom?.address ?? account.address
  })
  const [startRecipients] = useState(() => initialRecipients(initial, account))
  const [to, setTo] = useState<RecipientState>({ list: startRecipients.to, draft: '' })
  const [cc, setCc] = useState<RecipientState>({ list: startRecipients.cc, draft: '' })
  const [bcc, setBcc] = useState<RecipientState>({ list: startRecipients.bcc, draft: '' })
  const [showCcBcc, setShowCcBcc] = useState(
    () => startRecipients.cc.length > 0 || startRecipients.bcc.length > 0
  )
  const [suggestions, setSuggestions] = useState<RecipientSuggestion[]>([])
  const [subject, setSubject] = useState(() => {
    if (openedDraft) return openedDraft.subject
    if (initial.subject) return initial.subject
    const original = initial.message
    if (!original) return ''
    if (initial.mode === 'forward') return prefixed(original.subject, 'FW: ')
    if (initial.mode === 'reply' || initial.mode === 'replyAll') return prefixed(original.subject, 'RE: ')
    return ''
  })
  const [attachments, setAttachments] = useState<PickedAttachment[]>([])
  const [dragging, setDragging] = useState(false)
  const dragDepth = useRef(0)
  // Attachments already on the draft: carried by a forward, opened from Drafts, or saved just now.
  const [carried, setCarried] = useState<AttachmentInfo[]>(() =>
    openedDraft ? openedDraft.attachments.filter((attachment) => !attachment.isInline) : []
  )
  const [draftId, setDraftId] = useState<string | null>(openedDraft?.id ?? null)
  const [sending, setSending] = useState(false)
  const [savingDraft, setSavingDraft] = useState(false)
  const [progress, setProgress] = useState('')
  const [error, setError] = useState<string | null>(null)
  const editor = useRef<HTMLDivElement>(null)
  // What the composer held when it opened (or at its last save), so edits can be told apart.
  const baseline = useRef('')
  const savedOnce = useRef(false)
  // The From list is drawn by the app: Chromium's native option list ignored every colour the
  // stylesheet set, so on some desktop themes its rows came out white on white.
  const [fromOpen, setFromOpen] = useState(false)
  const [fromActive, setFromActive] = useState(0)
  const fromWrap = useRef<HTMLDivElement>(null)
  const fromButton = useRef<HTMLButtonElement>(null)

  // Contacts and past correspondents are fetched once per compose; the fields filter locally.
  useEffect(() => {
    let alive = true
    api
      .recipientSuggestions(context)
      .then((list) => {
        if (alive) setSuggestions(list)
      })
      // Suggestions are a convenience: failing to load them must not block writing.
      .catch(() => undefined)
    return () => {
      alive = false
    }
  }, [context.accountId, context.mailbox])

  /** Everything a field holds, including text not yet turned into a chip. */
  const recipientsOf = (state: RecipientState): EmailAddress[] => [
    ...state.list,
    ...parseRecipients(state.draft)
  ]

  /** The composer's content as one string, so a save can tell edits from an untouched draft. */
  const snapshot = (files: PickedAttachment[] = attachments): string =>
    JSON.stringify({
      to: recipientsOf(to).map((recipient) => recipient.address.trim().toLowerCase()),
      cc: recipientsOf(cc).map((recipient) => recipient.address.trim().toLowerCase()),
      bcc: recipientsOf(bcc).map((recipient) => recipient.address.trim().toLowerCase()),
      subject: subject.trim(),
      body: (editor.current?.innerHTML ?? '').trim(),
      files: files.map((file) => `${file.name}:${file.size}`)
    })

  const dirty = () => snapshot() !== baseline.current

  const title = openedDraft
    ? 'Draft'
    : initial.mode === 'reply'
      ? 'Reply'
      : initial.mode === 'replyAll'
        ? 'Reply all'
        : initial.mode === 'forward'
          ? 'Forward'
          : 'New message'

  const bodyPlaceholder = 'Write your message…'
  const sendingAsOther = from.toLowerCase() !== owner.toLowerCase()

  const fromIndex = Math.max(
    0,
    identities.findIndex((identity) => identity.address.toLowerCase() === from.toLowerCase())
  )
  const selectedIdentity = identities[fromIndex]

  const openFrom = (index = fromIndex) => {
    setFromActive(index)
    setFromOpen(true)
  }

  const chooseFrom = (identity: Identity) => {
    setFrom(identity.address)
    setFromOpen(false)
    fromButton.current?.focus()
  }

  const onFromKeyDown = (event: ReactKeyboardEvent<HTMLButtonElement>) => {
    const count = identities.length
    if (!count) return
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault()
      if (!fromOpen) {
        openFrom(event.key === 'ArrowDown' ? fromIndex : count - 1)
        return
      }
      const step = event.key === 'ArrowDown' ? 1 : -1
      setFromActive((current) => (current + step + count) % count)
      return
    }
    if (!fromOpen) return
    if (event.key === 'Home' || event.key === 'End') {
      event.preventDefault()
      setFromActive(event.key === 'Home' ? 0 : count - 1)
      return
    }
    if (event.key === 'Enter' || event.key === ' ') {
      event.preventDefault()
      const identity = identities[fromActive]
      if (identity) chooseFrom(identity)
      return
    }
    if (event.key === 'Escape') {
      event.preventDefault()
      // The composer closes itself on Escape; while this list is open Escape only closes it.
      event.stopPropagation()
      setFromOpen(false)
      fromButton.current?.focus()
      return
    }
    if (event.key === 'Tab') setFromOpen(false)
  }

  useEffect(() => {
    if (!fromOpen) return
    const dismiss = (event: MouseEvent) => {
      if (!fromWrap.current?.contains(event.target as Node)) setFromOpen(false)
    }
    document.addEventListener('mousedown', dismiss)
    return () => document.removeEventListener('mousedown', dismiss)
  }, [fromOpen])
  // Reply and reply-all share the reply signature; each mode may be blank (no signature).
  const signature =
    (initial.mode === 'forward'
      ? signatures.forward
      : initial.mode === 'new'
        ? signatures.new
        : signatures.reply
    ).trim()

  useEffect(() => {
    const body = editor.current
    if (!body) return
    if (openedDraft) {
      // A draft comes back as it was left: its body already holds the signature and quoted thread.
      body.innerHTML = sanitizeEmailHtml(openedDraft.bodyHtml) || '<div><br></div>'
      baseline.current = snapshot()
      return
    }
    // A mailto: link brings its body as plain text, so it is escaped and kept above the signature.
    const supplied = initial.body?.trim() ?? ''
    const opening = supplied ? `<div>${escapeHtml(supplied).replace(/\r?\n/g, '<br>')}</div>` : ''
    if (signature) {
      // A blank first line keeps typing above the signature instead of running into it.
      body.innerHTML = `${opening || '<div><br></div>'}${signatureToHtml(signature)}`
    } else if (opening) {
      body.innerHTML = opening
    }
    baseline.current = snapshot()
    if (supplied) {
      // The caret belongs after the text the link supplied, not in the To field.
      body.focus()
      caretToEnd(body)
      return
    }
    // A new or forwarded message starts with the people to send it to, not the body.
    if (initial.mode === 'new' || initial.mode === 'forward') return
    body.focus()
    if (signature) caretToStart(body)
  }, [])

  // A draft carries its quote inside the body, so only a fresh reply or forward needs one here.
  const [quoteHtml, setQuoteHtml] = useState(() =>
    openedDraft ? '' : initial.message ? sanitizeEmailHtml(initial.message.bodyHtml) : ''
  )

  // Exchange carries these into the forwarded draft itself, so they are shown but not re-uploaded.
  const forwardedAttachments = initial.mode === 'forward' ? initial.message?.attachments ?? [] : []

  const [linkUrl, setLinkUrl] = useState('')
  const [imageUrl, setImageUrl] = useState('')
  // The selection in the body, kept because opening a toolbar menu moves focus to its field.
  const savedRange = useRef<Range | null>(null)

  const execute = (command: string) => {
    editor.current?.focus()
    document.execCommand(command)
  }

  const rememberSelection = () => {
    const body = editor.current
    const selection = document.getSelection()
    if (!body || !selection || !selection.rangeCount) {
      savedRange.current = null
      return
    }
    const range = selection.getRangeAt(0)
    savedRange.current = body.contains(range.startContainer) ? range.cloneRange() : null
  }

  const restoreSelection = () => {
    const body = editor.current
    if (!body) return
    body.focus()
    const range = savedRange.current
    if (!range || !body.contains(range.startContainer)) {
      caretToStart(body)
      return
    }
    const selection = document.getSelection()
    selection?.removeAllRanges()
    selection?.addRange(range)
  }

  /** Wraps the selected text in a link, or inserts the address itself when nothing is selected. */
  const insertLink = (menu: Element | null) => {
    const href = formatUrl(linkUrl, true)
    if (!href) return
    const selected = savedRange.current?.toString().trim() ?? ''
    restoreSelection()
    if (selected) document.execCommand('createLink', false, href)
    else document.execCommand('insertHTML', false, `<a href="${escapeHtml(href)}">${escapeHtml(href)}</a>`)
    rememberSelection()
    setLinkUrl('')
    menu?.removeAttribute('open')
  }

  const insertTable = (size: number, menu: Element | null) => {
    const cell = 'style="border:1px solid #c8d1de;padding:6px 8px"'
    const header = `<tr>${`<th ${cell}>&nbsp;</th>`.repeat(size)}</tr>`
    const bodyRow = `<tr>${`<td ${cell}><br></td>`.repeat(size)}</tr>`
    restoreSelection()
    document.execCommand(
      'insertHTML',
      false,
      `<table style="border-collapse:collapse">${header}${bodyRow.repeat(size - 1)}</table><p><br></p>`
    )
    rememberSelection()
    menu?.removeAttribute('open')
  }

  const insertImage = (menu: Element | null) => {
    const src = formatUrl(imageUrl)
    if (!src) return
    restoreSelection()
    document.execCommand(
      'insertHTML',
      false,
      `<img src="${escapeHtml(src)}" alt="" style="max-width:100%;height:auto">`
    )
    rememberSelection()
    setImageUrl('')
    menu?.removeAttribute('open')
  }

  /** Drops an emoji in where the caret was, which the toolbar menu saved on the way out. */
  const insertEmoji = (emoji: string) => {
    restoreSelection()
    document.execCommand('insertText', false, emoji)
    rememberSelection()
  }

  /** Move into the body, keeping the caret where it was or starting it on the first line. */
  const focusBody = () => {
    const body = editor.current
    if (!body) return
    const selection = document.getSelection()
    const inside = Boolean(
      selection && selection.rangeCount > 0 && body.contains(selection.getRangeAt(0).startContainer)
    )
    body.focus()
    if (!inside) caretToStart(body)
  }

  /** Values for {placeholders}, read from the message being written right now. */
  const templateValues = (): TemplateValues => {
    const original = initial.message
    const primary = recipientsOf(to)[0]
    const identity = identities.find((item) => item.address.toLowerCase() === from.toLowerCase())
    return {
      sender: original ? displayName(original.from) : '',
      recipient: primary ? displayName(primary) : '',
      firstName: firstWord(primary ? displayName(primary) : original ? displayName(original.from) : ''),
      subject: original?.subject ?? subject,
      me: identity?.displayName ?? ''
    }
  }

  /** Drops the template body in at the caret (or at the end when the editor has no focus). */
  const insertTemplate = (template: MailTemplate) => {
    const target = editor.current
    const values = templateValues()
    const html = applyTemplateTokens(sanitizeEmailHtml(template.body), values, { html: true })
    if (target) {
      target.focus()
      const selection = window.getSelection()
      const insideEditor =
        selection !== null &&
        selection.rangeCount > 0 &&
        selection.anchorNode !== null &&
        target.contains(selection.anchorNode)
      if (insideEditor && selection) {
        const range = selection.getRangeAt(0)
        range.deleteContents()
        const fragment = range.createContextualFragment(html)
        const last = fragment.lastChild
        range.insertNode(fragment)
        if (last) {
          const after = document.createRange()
          after.setStartAfter(last)
          after.collapse(true)
          selection.removeAllRanges()
          selection.addRange(after)
        }
      } else {
        target.insertAdjacentHTML('beforeend', html)
      }
    }
    if (!subject.trim() && template.subject) setSubject(applyTemplateTokens(template.subject, values))
  }

  /** Adds files as pending attachments, applying the same 150 MB limit as the file picker. */
  const attachFiles = (files: File[]) => {
    if (!files.length) return
    const used = attachments.reduce((total, item) => total + item.size, 0)
    const incoming = files.reduce((total, file) => total + file.size, 0)
    if (incoming + used > MAX_ATTACHMENT_TOTAL) {
      push('Attachments are limited to 150 MB in total for a single message.', 'error')
      return
    }
    setAttachments((current) => [
      ...current,
      ...files.map((file) => ({
        name: file.name,
        contentType: file.type || 'application/octet-stream',
        size: file.size,
        file
      }))
    ])
  }

  const addAttachments = async () => {
    try {
      const picked = await api.pickAttachments()
      if (!picked.length) return
      attachFiles(picked.map((item) => item.file))
    } catch (attachmentError) {
      push(errorMessage(attachmentError), 'error')
    }
  }

  const hasFiles = (event: ReactDragEvent | DragEvent): boolean =>
    Array.from(event.dataTransfer?.types ?? []).includes('Files')

  const onDragEnter = (event: ReactDragEvent<HTMLDivElement>) => {
    if (!hasFiles(event)) return
    event.preventDefault()
    dragDepth.current += 1
    setDragging(true)
  }

  const onDragOver = (event: ReactDragEvent<HTMLDivElement>) => {
    if (!hasFiles(event)) return
    event.preventDefault()
    event.dataTransfer.dropEffect = 'copy'
  }

  const onDragLeave = (event: ReactDragEvent<HTMLDivElement>) => {
    if (!hasFiles(event)) return
    dragDepth.current = Math.max(0, dragDepth.current - 1)
    if (!dragDepth.current) setDragging(false)
  }

  const onDrop = (event: ReactDragEvent<HTMLDivElement>) => {
    if (!hasFiles(event)) return
    event.preventDefault()
    dragDepth.current = 0
    setDragging(false)
    attachFiles(Array.from(event.dataTransfer.files))
  }

  // A file dropped beside the composer must never navigate the extension page away from the draft.
  useEffect(() => {
    const guard = (event: DragEvent) => {
      if (!hasFiles(event)) return
      event.preventDefault()
      if (event.type === 'drop') {
        dragDepth.current = 0
        setDragging(false)
      }
    }
    window.addEventListener('dragover', guard)
    window.addEventListener('drop', guard)
    return () => {
      window.removeEventListener('dragover', guard)
      window.removeEventListener('drop', guard)
    }
  }, [])

  const composeRequest = (): ComposeRequest => ({
    from: {
      address: from,
      name: identities.find((identity) => identity.address.toLowerCase() === from.toLowerCase())?.displayName ?? ''
    },
    to: recipientsOf(to),
    cc: recipientsOf(cc),
    bcc: recipientsOf(bcc),
    subject,
    bodyHtml: editor.current?.innerHTML ?? '',
    quoteHtml,
    mode: initial.mode as ComposeMode,
    replyToId: initial.message?.id
  })

  /** A save put this message in Drafts; remember it so later saves update the same draft. */
  const rememberDraft = (id: string, quote: string, attached: PickedAttachment[]) => {
    setDraftId(id)
    if (quote) setQuoteHtml(quote)
    if (attached.length) {
      const saved = attached.map((file) => ({
        id: `draft:${file.name}:${file.size}`,
        name: file.name,
        contentType: file.contentType,
        size: file.size,
        isInline: false
      }))
      setAttachments((current) => current.filter((item) => !attached.includes(item)))
      setCarried((current) => [...current, ...saved])
    }
    savedOnce.current = true
    onDraftChange()
  }

  /** Writes the message into the mailbox's Drafts folder, or updates the draft already there. */
  const saveAsDraft = async () => {
    if (sending || savingDraft) return
    setError(null)
    if (!from) {
      setError('Choose a From address.')
      return
    }
    if (!dirty()) {
      push(draftId ? 'That draft is already saved.' : 'Write something before saving a draft.')
      return
    }
    setSavingDraft(true)
    setProgress('')
    try {
      const saved = await api.saveDraft(context, draftId, composeRequest(), attachments, setProgress)
      rememberDraft(saved.id, saved.quote, saved.attached)
      // Everything on screen is on the draft now, so closing it is no longer a discard.
      baseline.current = snapshot([])
      push('Draft saved')
    } catch (saveError) {
      // Files that did reach the draft stay there; the rest are still waiting in the composer.
      if (saveError instanceof DraftSaveError) {
        rememberDraft(saveError.draftId, saveError.quote, saveError.attached)
      }
      setError(errorMessage(saveError))
    } finally {
      setSavingDraft(false)
      setProgress('')
    }
  }

  const close = async () => {
    if (dirty()) {
      const keepSaved = Boolean(draftId) && savedOnce.current
      const question = keepSaved
        ? 'Discard your unsaved changes?'
        : draftId
          ? 'Discard this draft?'
          : 'Discard this message?'
      if (!window.confirm(question)) return
      // A draft that was never saved from here is what the user is throwing away.
      if (draftId && !keepSaved) {
        try {
          await api.discardDraft(context, draftId)
          setDraftId(null)
          onDraftChange()
        } catch (discardError) {
          push(errorMessage(discardError), 'error')
        }
      }
    }
    onClose()
  }

  const send = async () => {
    setError(null)
    const recipients = [...recipientsOf(to), ...recipientsOf(cc), ...recipientsOf(bcc)]
    if (!recipients.length) {
      setError('Add at least one recipient.')
      return
    }
    if (!from) {
      setError('Choose a From address.')
      return
    }
    setSending(true)
    setProgress('')
    try {
      await api.send(context, composeRequest(), attachments, setProgress, draftId ?? undefined)
      push('Message sent')
      onSent()
      onClose()
    } catch (sendError) {
      // Sending a draft saves it first, so a failed attachment still leaves a real draft behind.
      if (sendError instanceof DraftSaveError) {
        rememberDraft(sendError.draftId, sendError.quote, sendError.attached)
      }
      setError(errorMessage(sendError))
    } finally {
      setSending(false)
      setProgress('')
    }
  }

  return (
    <div className="overlay" role="dialog" aria-modal="true" aria-label={title}>
      <div
        className="composer"
        onDragEnter={onDragEnter}
        onDragOver={onDragOver}
        onDragLeave={onDragLeave}
        onDrop={onDrop}
        onKeyDown={(event) => {
          if ((event.metaKey || event.ctrlKey) && event.key === 'Enter') {
            event.preventDefault()
            void send()
            return
          }
          if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 's') {
            event.preventDefault()
            void saveAsDraft()
            return
          }
          if (event.key === 'Escape') void close()
        }}
      >
        <div className="composer-head">
          <strong>{title}</strong>
          <div className="row" style={{ gap: 4 }}>
            <button
              type="button"
              className="icon-btn"
              onClick={() => void close()}
              title="Close"
              aria-label="Close"
            >
              <Icon name="close" size={16} />
            </button>
          </div>
        </div>

        <div className="composer-scroll">
          <div className="composer-fields">
            <div className="field">
              <label htmlFor="compose-from">From</label>
              <div className="from-picker" ref={fromWrap}>
                <button
                  type="button"
                  id="compose-from"
                  ref={fromButton}
                  className="from-trigger"
                  aria-haspopup="listbox"
                  aria-expanded={fromOpen}
                  aria-activedescendant={fromOpen ? `from-option-${fromActive}` : undefined}
                  title="Choose the address to send from"
                  onClick={() => (fromOpen ? setFromOpen(false) : openFrom())}
                  onKeyDown={onFromKeyDown}
                >
                  <span className="from-name">{selectedIdentity?.displayName || from}</span>
                  <span className="from-address">&lt;{selectedIdentity?.address ?? from}&gt;</span>
                  {selectedIdentity?.kind === 'shared' || selectedIdentity?.kind === 'sendAs' ? (
                    <span className="from-kind">
                      {selectedIdentity.kind === 'shared' ? 'shared mailbox' : 'send as'}
                    </span>
                  ) : null}
                  <Icon name="chevronDown" size={14} />
                </button>
                {fromOpen ? (
                  <div className="from-menu" role="listbox" aria-labelledby="compose-from">
                    {identities.map((identity, index) => (
                      <button
                        key={identity.address}
                        type="button"
                        role="option"
                        id={`from-option-${index}`}
                        tabIndex={-1}
                        aria-selected={identity.address.toLowerCase() === from.toLowerCase()}
                        className={`from-option ${index === fromActive ? 'active' : ''}`}
                        onClick={() => chooseFrom(identity)}
                        onMouseEnter={() => setFromActive(index)}
                      >
                        <span className="from-option-main">
                          <span className="from-option-name">
                            {identity.displayName || identity.address}
                          </span>
                          <span className="from-option-address">{identity.address}</span>
                        </span>
                        {identity.kind === 'shared' || identity.kind === 'sendAs' ? (
                          <span className="from-kind">
                            {identity.kind === 'shared' ? 'shared mailbox' : 'send as'}
                          </span>
                        ) : null}
                        {identity.address.toLowerCase() === from.toLowerCase() ? (
                          <Icon name="check" size={14} />
                        ) : null}
                      </button>
                    ))}
                  </div>
                ) : null}
              </div>
            </div>
            <RecipientField
              id="compose-to"
              label="To"
              value={to}
              onChange={setTo}
              suggestions={suggestions}
              autoFocus={initial.mode === 'new' || initial.mode === 'forward'}
              trailing={
                !showCcBcc ? (
                  <button type="button" className="btn small ghost" onClick={() => setShowCcBcc(true)}>
                    Cc/Bcc
                  </button>
                ) : null
              }
            />
            {showCcBcc ? (
              <>
                <RecipientField
                  id="compose-cc"
                  label="Cc"
                  value={cc}
                  onChange={setCc}
                  suggestions={suggestions}
                />
                <RecipientField
                  id="compose-bcc"
                  label="Bcc"
                  value={bcc}
                  onChange={setBcc}
                  suggestions={suggestions}
                />
              </>
            ) : null}
            <div className="field">
              <label htmlFor="compose-subject">Subject</label>
              <input
                id="compose-subject"
                value={subject}
                placeholder="Subject"
                onChange={(event) => setSubject(event.target.value)}
                onKeyDown={(event) => {
                  // Tab out of Subject lands in the body, not on the formatting buttons.
                  if (event.key === 'Tab' && !event.shiftKey) {
                    event.preventDefault()
                    focusBody()
                  }
                }}
              />
            </div>
          </div>

          {attachments.length ? (
            <div className="chip-list">
              {attachments.map((attachment) => (
                <span className="chip" key={`${attachment.name}-${attachment.size}`}>
                  <Icon name="paperclip" size={12} />
                  {attachment.name}
                  <span className="hint">{formatBytes(attachment.size)}</span>
                  <button
                    type="button"
                    aria-label={`Remove ${attachment.name}`}
                    onClick={() =>
                      setAttachments((current) => current.filter((item) => item !== attachment))
                    }
                  >
                    <Icon name="close" size={12} />
                  </button>
                </span>
              ))}
            </div>
          ) : null}

          {forwardedAttachments.length ? (
            <div className="chip-list">
              {forwardedAttachments.map((attachment) => (
                <span className="chip" key={attachment.id} title="Carried over from the original message">
                  <Icon name="paperclip" size={12} />
                  {attachment.name}
                  <span className="hint">{formatBytes(attachment.size)}</span>
                  <span className="hint">· forwarded</span>
                </span>
              ))}
            </div>
          ) : null}

          {carried.length ? (
            <div className="chip-list">
              {carried.map((attachment) => (
                <span className="chip" key={attachment.id} title="Saved with this draft">
                  <Icon name="paperclip" size={12} />
                  {attachment.name}
                  <span className="hint">{formatBytes(attachment.size)}</span>
                  <span className="hint">· in draft</span>
                </span>
              ))}
            </div>
          ) : null}

          <div className="editor-toolbar">
            <button type="button" className="icon-btn" title="Bold" onClick={() => execute('bold')}>
              <Icon name="bold" size={15} />
            </button>
            <button type="button" className="icon-btn" title="Italic" onClick={() => execute('italic')}>
              <Icon name="italic" size={15} />
            </button>
            <button type="button" className="icon-btn" title="Underline" onClick={() => execute('underline')}>
              <Icon name="underline" size={15} />
            </button>
            <button
              type="button"
              className="icon-btn"
              title="Bulleted list"
              onClick={() => execute('insertUnorderedList')}
            >
              <Icon name="bullets" size={15} />
            </button>
            <button
              type="button"
              className="icon-btn"
              title="Numbered list"
              onClick={() => execute('insertOrderedList')}
            >
              <Icon name="numbered" size={15} />
            </button>
            <details className="quick-wrap">
              <summary
                className="icon-btn"
                title="Insert link"
                aria-label="Insert link"
                onMouseDown={rememberSelection}
              >
                <Icon name="link" size={15} />
              </summary>
              <div className="quick-menu">
                <div className="quick-menu-head">Insert link</div>
                <input
                  className="quick-field"
                  type="text"
                  inputMode="url"
                  placeholder="https://example.com"
                  aria-label="Link address"
                  value={linkUrl}
                  onChange={(event) => setLinkUrl(event.target.value)}
                  onKeyDown={(event) => {
                    if (event.key === 'Enter') {
                      event.preventDefault()
                      insertLink(event.currentTarget.closest('details'))
                    }
                  }}
                />
                <button
                  type="button"
                  className="btn small primary"
                  onClick={(event) => insertLink(event.currentTarget.closest('details'))}
                >
                  Insert link
                </button>
              </div>
            </details>
            <details className="quick-wrap">
              <summary
                className="icon-btn"
                title="Insert table"
                aria-label="Insert table"
                onMouseDown={rememberSelection}
              >
                <Icon name="table" size={15} />
              </summary>
              <div className="quick-menu">
                <div className="quick-menu-head">Insert table</div>
                {[2, 3, 4].map((size) => (
                  <button
                    key={size}
                    type="button"
                    className="quick-item"
                    onClick={(event) => insertTable(size, event.currentTarget.closest('details'))}
                  >
                    <span>{`${size} × ${size}`}</span>
                    <span className="hint">{`Header row and ${size - 1} body row${size === 2 ? '' : 's'}`}</span>
                  </button>
                ))}
              </div>
            </details>
            <details className="quick-wrap">
              <summary
                className="icon-btn"
                title="Insert image"
                aria-label="Insert image"
                onMouseDown={rememberSelection}
              >
                <Icon name="image" size={15} />
              </summary>
              <div className="quick-menu">
                <div className="quick-menu-head">Insert image from a web address</div>
                <input
                  className="quick-field"
                  type="text"
                  inputMode="url"
                  placeholder="https://example.com/photo.jpg"
                  aria-label="Image address"
                  value={imageUrl}
                  onChange={(event) => setImageUrl(event.target.value)}
                  onKeyDown={(event) => {
                    if (event.key === 'Enter') {
                      event.preventDefault()
                      insertImage(event.currentTarget.closest('details'))
                    }
                  }}
                />
                <button
                  type="button"
                  className="btn small primary"
                  onClick={(event) => insertImage(event.currentTarget.closest('details'))}
                >
                  Insert image
                </button>
              </div>
            </details>
            {templates.length ? (
              <details
                className="quick-wrap"
                onBlur={(event) => {
                  if (!event.currentTarget.contains(event.relatedTarget as Node | null)) {
                    event.currentTarget.removeAttribute('open')
                  }
                }}
              >
                <summary className="icon-btn" title="Insert template" aria-label="Insert template">
                  <Icon name="template" size={15} />
                </summary>
                <div className="quick-menu" role="menu">
                  <div className="quick-menu-head">Templates</div>
                  {templates.map((template) => (
                    <button
                      key={template.id}
                      type="button"
                      role="menuitem"
                      className="quick-item"
                      onClick={(event) => {
                        event.currentTarget.closest('details')?.removeAttribute('open')
                        insertTemplate(template)
                      }}
                    >
                      <span>{template.name}</span>
                      {template.subject ? <span className="hint">{template.subject}</span> : null}
                    </button>
                  ))}
                </div>
              </details>
            ) : null}
            <EmojiPicker onRemember={rememberSelection} onPick={insertEmoji} />
            <div className="spacer" />
            <button type="button" className="icon-btn" title="Attach files" onClick={addAttachments}>
              <Icon name="paperclip" size={15} />
            </button>
          </div>

          <div
            className="editor"
            ref={editor}
            contentEditable
            suppressContentEditableWarning
            role="textbox"
            aria-multiline="true"
            aria-label="Message body"
            data-placeholder={bodyPlaceholder}
            onKeyUp={rememberSelection}
            onMouseUp={rememberSelection}
          />

          {sendingAsOther ? (
            <div className="hint" style={{ padding: '0 18px 8px' }}>
              Sending as {from}. Exchange applies Send As or Send on Behalf based on the mailbox permissions granted
              to {account.address}.
            </div>
          ) : null}
          {initial.message ? (
            <div className="hint" style={{ padding: '0 18px 8px' }}>
              {forwardedAttachments.length
                ? 'The original message and its attachments are included below your text.'
                : 'The original message is quoted below your text.'}
            </div>
          ) : null}
          {error ? <div className="error-box" style={{ margin: '0 18px 10px' }}>{error}</div> : null}
        </div>

        <div className="composer-foot">
          <button
            type="button"
            className="btn primary"
            onClick={() => void send()}
            disabled={sending || savingDraft}
          >
            <Icon name="send" size={15} />
            {sending ? 'Sending…' : 'Send'}
          </button>
          <button
            type="button"
            className="btn ghost"
            onClick={() => void saveAsDraft()}
            disabled={sending || savingDraft}
            title="Save draft (Ctrl+S)"
          >
            <Icon name="save" size={15} />
            {savingDraft ? 'Saving…' : 'Save draft'}
          </button>
          <button
            type="button"
            className="btn ghost"
            onClick={addAttachments}
            disabled={sending || savingDraft}
          >
            <Icon name="paperclip" size={15} /> Attach
          </button>
          <div className="spacer" />
          <span className="hint">
            {sending || savingDraft
              ? progress || 'Working…'
              : 'Ctrl+Enter to send · Ctrl+S to save a draft'}
          </span>
          <button
            type="button"
            className="icon-btn"
            onClick={() => void close()}
            title="Discard"
            aria-label="Discard"
          >
            <Icon name="trash" size={16} />
          </button>
        </div>

        {dragging ? (
          <div className="composer-drop" aria-hidden="true">
            <Icon name="paperclip" size={22} />
            <strong>Drop files to attach</strong>
          </div>
        ) : null}
      </div>
    </div>
  )
}
