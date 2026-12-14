import { useState } from 'react'
import type { Contact, ContactInput, MailboxContext } from '@shared/types'
import { api, errorMessage } from '../api'
import { formatRecipientField, parseRecipients } from '../utils'
import { Modal } from './ui'

type Props = {
  context: MailboxContext
  /** null creates a new contact; a contact edits that item. */
  contact: Contact | null
  onClose: () => void
  onSaved: (contact: Contact) => void
}

export function ContactDialog({ context, contact, onClose, onSaved }: Props) {
  const [displayName, setDisplayName] = useState(contact?.displayName ?? '')
  const [emails, setEmails] = useState(contact ? formatRecipientField(contact.emailAddresses) : '')
  const [companyName, setCompanyName] = useState(contact?.companyName ?? '')
  const [jobTitle, setJobTitle] = useState(contact?.jobTitle ?? '')
  const [mobilePhone, setMobilePhone] = useState(contact?.mobilePhone ?? '')
  const [businessPhones, setBusinessPhones] = useState(contact?.businessPhones.join(', ') ?? '')
  const [error, setError] = useState<string | null>(null)
  const [saving, setSaving] = useState(false)

  const save = async () => {
    setError(null)
    const name = displayName.trim()
    if (!name) {
      setError('Give the contact a name.')
      return
    }
    const input: ContactInput = {
      displayName: name,
      emailAddresses: parseRecipients(emails),
      companyName: companyName.trim(),
      jobTitle: jobTitle.trim(),
      mobilePhone: mobilePhone.trim(),
      businessPhones: businessPhones
        .split(/[,;]+/)
        .map((value) => value.trim())
        .filter(Boolean)
    }
    setSaving(true)
    try {
      const saved = contact
        ? await api.updateContact(context, contact.id, input)
        : await api.createContact(context, input)
      onSaved(saved)
      onClose()
    } catch (saveError) {
      setError(errorMessage(saveError))
    } finally {
      setSaving(false)
    }
  }

  return (
    <Modal
      title={contact ? 'Edit contact' : 'New contact'}
      onClose={onClose}
      footer={
        <>
          <button type="button" className="btn primary" onClick={save} disabled={saving}>
            {saving ? 'Saving…' : contact ? 'Save changes' : 'Create contact'}
          </button>
          <button type="button" className="btn ghost" onClick={onClose}>
            Cancel
          </button>
        </>
      }
    >
      <div
        style={{ padding: '14px 18px 18px' }}
        onKeyDown={(event) => {
          if (event.key === 'Enter' && !saving) {
            event.preventDefault()
            void save()
          }
        }}
      >
        <div className="field-stack">
          <label>
            Name
            <input
              className="input"
              value={displayName}
              placeholder="Ada Lovelace"
              autoFocus
              onChange={(event) => setDisplayName(event.target.value)}
            />
          </label>
          <label>
            Email
            <input
              className="input"
              value={emails}
              placeholder="ada@contoso.com"
              onChange={(event) => setEmails(event.target.value)}
            />
          </label>
          <div className="row wrap" style={{ gap: 10 }}>
            <label style={{ flex: 1, minWidth: 180 }}>
              Company
              <input
                className="input"
                value={companyName}
                onChange={(event) => setCompanyName(event.target.value)}
              />
            </label>
            <label style={{ flex: 1, minWidth: 180 }}>
              Job title
              <input
                className="input"
                value={jobTitle}
                onChange={(event) => setJobTitle(event.target.value)}
              />
            </label>
          </div>
          <div className="row wrap" style={{ gap: 10 }}>
            <label style={{ flex: 1, minWidth: 180 }}>
              Business phone
              <input
                className="input"
                value={businessPhones}
                placeholder="+61 3 6334 0617"
                onChange={(event) => setBusinessPhones(event.target.value)}
              />
            </label>
            <label style={{ flex: 1, minWidth: 180 }}>
              Mobile
              <input
                className="input"
                value={mobilePhone}
                onChange={(event) => setMobilePhone(event.target.value)}
              />
            </label>
          </div>
          <div className="hint">
            Several addresses or phone numbers can be separated with commas. Contacts are saved in the mailbox you are
            viewing.
          </div>
        </div>
        {error ? <div className="error-box" style={{ marginTop: 12 }}>{error}</div> : null}
      </div>
    </Modal>
  )
}
