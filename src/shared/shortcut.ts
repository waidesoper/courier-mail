/** One-key shortcuts for quick actions, shared by the worker (storage) and the app page (input). */

/** Keys the mail list answers to itself, so a quick action may not take them. */
const RESERVED: Record<string, string> = {
  e: 'archive',
  f: 'forward',
  j: 'next message',
  k: 'previous message',
  r: 'reply or reply all',
  u: 'mark read or unread'
}

/**
 * Keeps only the shape of a shortcut: one letter or one digit, in lower case. Anything else — an
 * empty field, a whole word, a modifier combo — becomes '' so the action simply has no shortcut.
 */
export function normalizeShortcut(value: unknown): string {
  if (typeof value !== 'string') return ''
  const key = value.trim().toLowerCase()
  return /^[a-z0-9]$/.test(key) ? key : ''
}

/** Why a typed shortcut cannot be used, or '' when it can. An empty field is allowed. */
export function shortcutProblem(value: string): string {
  if (!value.trim()) return ''
  const key = normalizeShortcut(value)
  if (!key) return 'A shortcut is one letter or one digit, for example g or 1.'
  const taken = RESERVED[key]
  if (taken) return `${key.toUpperCase()} is already used by the mail list to ${taken}. Pick another key.`
  return ''
}

/** True when a key press is the one this shortcut listens for. */
export function matchesShortcut(event: KeyboardEvent, shortcut: string): boolean {
  if (!shortcut) return false
  return event.key.toLowerCase() === shortcut
}
