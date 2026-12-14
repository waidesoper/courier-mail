import type { ComposeMode, EmailAddress, MessageDetail } from '@shared/types'

export type View = 'mail' | 'calendar' | 'tasks' | 'contacts' | 'settings'

export type ComposeInit = {
  mode: ComposeMode
  message?: MessageDetail
  to?: string[]
  cc?: string[]
  bcc?: string[]
  subject?: string
  /** Plain-text body from a mailto: link, typed above the signature. */
  body?: string
  /** A draft opened from the Drafts folder, loaded back into the composer as it was saved. */
  draft?: MessageDetail
}

export type Identity = {
  address: string
  displayName: string
  kind: 'self' | 'shared' | 'sendAs'
}

/** Chips already in a To/Cc/Bcc field, plus the text still being typed into it. */
export type RecipientState = {
  list: EmailAddress[]
  draft: string
}
