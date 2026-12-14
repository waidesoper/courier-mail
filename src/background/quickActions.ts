import type { MessageDetail, QuickAction } from '@shared/types'

/** Values a quick action can drop into its endpoint URL or POST body. */
export type QuickActionFields = Record<string, string>

/** Endpoint templates may hold placeholders, so parse them with the tokens treated as text. */
export function endpointUrl(template: string): URL | null {
  try {
    return new URL(template.replace(/\{\{[^}]*\}\}/g, 'x').trim())
  } catch {
    return null
  }
}

/** An HTML body as readable text, for the `{{body}}` placeholder. */
function htmlToText(html: string): string {
  if (!html) return ''
  return html
    .replace(/<(script|style)[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|div|tr|td|th|li|h[1-6]|blockquote)>/gi, '\n')
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#(?:39|x27);|&apos;/gi, "'")
    .replace(/[ \t]+/g, ' ')
    .replace(/\s*\n\s*/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim()
}

export function quickActionFields(message: MessageDetail, mailbox: string): QuickActionFields {
  return {
    id: message.id,
    subject: message.subject,
    from: message.from.address,
    fromName: message.from.name,
    to: message.toRecipients.map((item) => item.address).join(', '),
    cc: message.ccRecipients.map((item) => item.address).join(', '),
    received: message.receivedDateTime,
    preview: message.bodyPreview,
    body: htmlToText(message.bodyHtml),
    folder: message.parentFolderName ?? '',
    conversationId: message.conversationId,
    webLink: message.webLink,
    mailbox
  }
}

const PLACEHOLDER = /\{\{\s*([\w.]+)\s*(?:\|\s*(url|json|raw)\s*)?\}\}/g

/**
 * Fills a template. Values are URL-encoded in the URL and left alone in the body, unless `|url`,
 * `|json` or `|raw` asks for something else. An unknown name is an error rather than a silent gap.
 */
export function renderTemplate(
  template: string,
  fields: QuickActionFields,
  mode: 'url' | 'body'
): string {
  return template.replace(PLACEHOLDER, (_match, rawName: string, filter?: string) => {
    const name = rawName.trim()
    if (!(name in fields)) {
      throw new Error(`Unknown quick action placeholder {{${name}}}. Check Settings → Quick actions.`)
    }
    const value = fields[name] ?? ''
    if (filter === 'json') return JSON.stringify(value)
    if (filter === 'raw') return value
    if (filter === 'url') return encodeURIComponent(value)
    return mode === 'url' ? encodeURIComponent(value) : value
  })
}

function bodyContentType(body: string): string {
  try {
    JSON.parse(body)
    return 'application/json'
  } catch {
    return 'text/plain; charset=utf-8'
  }
}

/**
 * Calls the action's endpoint with the message's fields filled in. Throws with an actionable message
 * on a refused permission, a timeout or a non-2xx answer, so a quick action never fails silently.
 */
export async function callQuickActionEndpoint(
  action: QuickAction,
  fields: QuickActionFields
): Promise<void> {
  const url = renderTemplate(action.url, fields, 'url').trim()
  let parsed: URL
  try {
    parsed = new URL(url)
  } catch {
    throw new Error(`“${action.name}” produced an endpoint that is not a valid URL: ${url}`)
  }
  if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
    throw new Error('Quick action endpoints have to use http or https.')
  }

  // Host access is granted from Settings when the action is added; without it the fetch would be
  // blocked as an ordinary cross-origin request.
  const allowed = await chrome.permissions.contains({
    origins: [`${parsed.protocol}//${parsed.hostname}/*`]
  })
  if (!allowed) {
    throw new Error(
      `Courier has not been given access to ${parsed.hostname}. Remove and re-add this quick action in Settings to allow it.`
    )
  }

  const init: RequestInit = {
    method: action.method,
    signal: AbortSignal.timeout(15_000),
    cache: 'no-store'
  }
  if (action.method === 'POST') {
    const body = renderTemplate(action.body, fields, 'body')
    if (body.trim()) {
      init.body = body
      init.headers = { 'Content-Type': bodyContentType(body) }
    }
  }

  let response: Response
  try {
    response = await fetch(url, init)
  } catch (error) {
    const detail = error instanceof Error ? error.message : String(error)
    throw new Error(`“${action.name}” could not reach ${parsed.hostname}: ${detail}`)
  }

  if (!response.ok) {
    const detail = (await response.text().catch(() => ''))
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 200)
    throw new Error(
      `“${action.name}” endpoint returned ${response.status}${response.statusText ? ` ${response.statusText}` : ''}${
        detail ? `: ${detail}` : ''
      }`
    )
  }

  // Read the body so the request is complete before the worker goes idle.
  await response.text().catch(() => '')
}
