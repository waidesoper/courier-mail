import DOMPurify from 'dompurify'
import type { EmailAddress } from '@shared/types'

export function startOfDay(date: Date): Date {
  const copy = new Date(date)
  copy.setHours(0, 0, 0, 0)
  return copy
}

export function addDays(date: Date, days: number): Date {
  const copy = new Date(date)
  copy.setDate(copy.getDate() + days)
  return copy
}

export function startOfWeek(date: Date, weekStartsOn = 0): Date {
  const copy = startOfDay(date)
  const diff = (copy.getDay() - weekStartsOn + 7) % 7
  return addDays(copy, -diff)
}

export function startOfMonth(date: Date): Date {
  return new Date(date.getFullYear(), date.getMonth(), 1)
}

export function isSameDay(a: Date, b: Date): boolean {
  return (
    a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate()
  )
}

export function localKey(date: Date): string {
  const month = String(date.getMonth() + 1).padStart(2, '0')
  const day = String(date.getDate()).padStart(2, '0')
  return `${date.getFullYear()}-${month}-${day}`
}

export function formatTime(iso: string): string {
  return new Date(iso).toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' })
}

export function formatListDate(iso: string): string {
  const date = new Date(iso)
  const now = new Date()
  if (isSameDay(date, now)) return formatTime(iso)
  const dayDiff = Math.round((startOfDay(now).getTime() - startOfDay(date).getTime()) / 86_400_000)
  if (dayDiff === 1) return 'Yesterday'
  if (date.getFullYear() === now.getFullYear()) {
    return date.toLocaleDateString(undefined, { month: 'short', day: 'numeric' })
  }
  return date.toLocaleDateString(undefined, { year: 'numeric', month: 'short', day: 'numeric' })
}

export function formatFullDate(iso: string): string {
  return new Date(iso).toLocaleString(undefined, {
    weekday: 'short',
    year: 'numeric',
    month: 'short',
    day: 'numeric',
    hour: 'numeric',
    minute: '2-digit'
  })
}

export function formatLongDay(date: Date): string {
  return date.toLocaleDateString(undefined, { weekday: 'long', month: 'long', day: 'numeric' })
}

export function formatMonthYear(date: Date): string {
  return date.toLocaleDateString(undefined, { month: 'long', year: 'numeric' })
}

export function initials(value: string): string {
  const cleaned = value.trim()
  if (!cleaned) return '?'
  const local = cleaned.includes('@') ? cleaned.split('@')[0]! : cleaned
  const words = local.split(/[\s._-]+/).filter(Boolean)
  if (words.length >= 2) return (words[0]![0]! + words[1]![0]!).toUpperCase()
  return local.slice(0, 2).toUpperCase()
}

export function avatarHue(seed: string): number {
  let hash = 0
  for (let index = 0; index < seed.length; index += 1) {
    hash = (hash * 31 + seed.charCodeAt(index)) % 360
  }
  return hash
}

export function displayName(person: EmailAddress): string {
  return person.name?.trim() || person.address
}

/**
 * One person for a hover tooltip: `Ada Lovelace <ada@example.com>`, or just the address when there
 * is no name, or the name is only a copy of the address.
 */
export function addressLabel(person: EmailAddress): string {
  const name = person.name?.trim() ?? ''
  const address = person.address.trim()
  return name && name.toLowerCase() !== address.toLowerCase() ? `${name} <${address}>` : address || name
}

export function recipientSummary(list: EmailAddress[], max = 3): string {
  if (!list.length) return ''
  const names = list.map((item) => displayName(item))
  if (names.length <= max) return names.join(', ')
  return `${names.slice(0, max).join(', ')} +${names.length - max}`
}

/**
 * Exchange has no forwarded flag, so this reads the subject prefix Outlook adds. Prefixes are
 * localised, replies can sit in front of one ("RE: FW: …") and a forward can be forwarded again.
 */
const FORWARD_PREFIX =
  /^\s*(?:(?:re|aw|sv|antw|res)\s*:\s*)*(?:fw|fwd|wg|tr|rv|enc|doorst|pd|vb|vs)\s*:/i

export function isForwarded(subject: string): boolean {
  return FORWARD_PREFIX.test(subject)
}

/** Parses "Ada Lovelace <ada@example.com>, bob@example.com" into address objects. */
export function parseRecipients(input: string): EmailAddress[] {
  return input
    .split(/[,;]+/)
    .map((chunk) => chunk.trim())
    .filter(Boolean)
    .map((chunk) => {
      const match = chunk.match(/^(.*?)<([^>]+)>$/)
      if (match) {
        return { name: (match[1] ?? '').trim().replace(/^"|"$/g, ''), address: (match[2] ?? '').trim() }
      }
      return { name: '', address: chunk.replace(/^"|"$/g, '') }
    })
    .filter((item) => item.address.includes('@'))
}

/** The composer fields a mailto: link can fill in. */
export type MailtoFields = {
  to: string[]
  cc: string[]
  bcc: string[]
  subject: string
  body: string
}

function decodeMailto(value: string): string {
  try {
    return decodeURIComponent(value)
  } catch {
    // A stray % is not worth failing the whole link over.
    return value
  }
}

/**
 * Reads `mailto:ada@example.com?cc=bob@example.com&subject=Hi&body=…` into composer fields, as RFC
 * 6068 writes them: addresses before the `?`, header values percent-encoded after it. Returns null
 * for anything that is not a mailto: link.
 */
export function parseMailto(uri: string): MailtoFields | null {
  const value = uri.trim()
  if (!/^mailto:/i.test(value)) return null
  const rest = value.slice('mailto:'.length)
  const split = rest.indexOf('?')
  const addressPart = split === -1 ? rest : rest.slice(0, split)
  const query = split === -1 ? '' : rest.slice(split + 1)
  const fields: MailtoFields = { to: [], cc: [], bcc: [], subject: '', body: '' }
  const addresses = (text: string, into: string[]) => {
    for (const recipient of parseRecipients(decodeMailto(text))) into.push(recipient.address)
  }
  if (addressPart.trim()) addresses(addressPart, fields.to)
  for (const pair of query.split('&')) {
    if (!pair) continue
    const equals = pair.indexOf('=')
    const name = decodeMailto(equals === -1 ? pair : pair.slice(0, equals)).trim().toLowerCase()
    const text = decodeMailto(equals === -1 ? '' : pair.slice(equals + 1))
    if (name === 'to') addresses(text, fields.to)
    else if (name === 'cc') addresses(text, fields.cc)
    else if (name === 'bcc') addresses(text, fields.bcc)
    else if (name === 'subject') fields.subject = text
    else if (name === 'body') fields.body = text.replace(/\r\n?/g, '\n')
  }
  return fields
}

/** Loose check used while typing: keeps half-finished text out of a recipient chip. */
export function isEmailAddress(value: string): boolean {
  return /^[^\s@]+@[^\s@]+$/.test(value.trim())
}

/**
 * Graph words 401/403 failures as Unauthorized/Forbidden. Any other failure (a rejected query, a
 * network drop) says nothing about consent, so the sign-in-again advice must not appear for it.
 */
export function looksLikeMissingPermission(message: string): boolean {
  return /forbidden|unauthorized|\b401\b|\b403\b|permission|consent|scope/i.test(message)
}

export function formatRecipientField(list: EmailAddress[]): string {
  return list.map((item) => (item.name ? `${item.name} <${item.address}>` : item.address)).join('; ')
}

export function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

/** True when a stored signature contains markup rather than plain text. */
function looksLikeHtml(value: string): boolean {
  return /<\/?[a-z][a-z0-9]*(\s[^>]*)?>/i.test(value)
}

/**
 * Turns a stored signature into HTML for the composer or the settings editor. HTML signatures are
 * sanitized; plain-text signatures (including ones saved before HTML was supported) are escaped
 * with their line breaks preserved.
 */
export function signatureToHtml(signature: string): string {
  if (looksLikeHtml(signature)) return sanitizeEmailHtml(signature)
  return signature
    .split(/\r?\n/)
    .map((line) => escapeHtml(line))
    .join('<br>')
}

export type TemplateValues = {
  sender: string
  recipient: string
  firstName: string
  subject: string
  me: string
}

/** First whitespace-delimited word of a display name, used for {first name}. */
export function firstWord(value: string): string {
  return value.trim().split(/\s+/)[0] ?? ''
}

/**
 * Replaces {token} placeholders with values taken from the message being written. Pass options.html
 * for a sanitized HTML body, where values must be escaped; leave it off for plain text such as a
 * subject line. Unknown tokens are left exactly as typed so a typo stays visible before sending.
 */
export function applyTemplateTokens(
  text: string,
  values: TemplateValues,
  options: { html?: boolean; now?: Date } = {}
): string {
  const now = options.now ?? new Date()
  const encode = options.html ? escapeHtml : (value: string) => value
  return text.replace(/\{([a-z][a-z ]{0,20})\}/gi, (match, rawKey: string) => {
    const key = rawKey.toLowerCase().replace(/\s+/g, ' ').trim()
    switch (key) {
      case 'sender':
        return encode(values.sender)
      case 'recipient':
        return encode(values.recipient || values.sender)
      case 'first name':
      case 'firstname':
        return encode(values.firstName || firstWord(values.sender))
      case 'subject':
        return encode(values.subject)
      case 'me':
        return encode(values.me)
      case 'date':
      case 'today':
        return encode(
          now.toLocaleDateString(undefined, { year: 'numeric', month: 'long', day: 'numeric' })
        )
      case 'time':
        return encode(now.toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' }))
      default:
        return match
    }
  })
}

/**
 * True when `address` is covered by the trusted senders list: an exact address, or a domain entry
 * written as `@example.com` (its sub-domains included).
 */
export function isTrustedSender(address: string, trusted: string[]): boolean {
  const clean = address.trim().toLowerCase()
  const at = clean.lastIndexOf('@')
  if (at < 1) return false
  const domain = clean.slice(at + 1)
  for (const value of trusted) {
    const rule = value.trim().toLowerCase()
    if (!rule) continue
    if (rule === clean) return true
    if (rule.startsWith('@')) {
      const allowed = rule.slice(1)
      if (domain === allowed || domain.endsWith(`.${allowed}`)) return true
    }
  }
  return false
}

export function sanitizeEmailHtml(html: string): string {
  return DOMPurify.sanitize(html, {
    USE_PROFILES: { html: true },
    FORBID_TAGS: ['script', 'style', 'link', 'iframe', 'object', 'embed', 'form', 'input', 'button', 'meta', 'base'],
    FORBID_ATTR: ['onerror', 'onload', 'onclick'],
    ADD_ATTR: ['target']
  })
}

export function hasRemoteImages(html: string): boolean {
  return /<img[^>]+src=["']https?:/i.test(html)
}

/** A quick action endpoint, with `{{placeholders}}` in the query treated as opaque text. */
export function endpointUrl(url: string): URL | null {
  try {
    return new URL(url.replace(/\{\{[^}]*\}\}/g, 'x').trim())
  } catch {
    return null
  }
}

/** `POST api.example.com` for a quick action list; falls back to the URL as typed. */
export function endpointLabel(method: string, url: string): string {
  const host = endpointUrl(url)?.hostname
  return host ? `${method} ${host}` : url
}

export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`
}
