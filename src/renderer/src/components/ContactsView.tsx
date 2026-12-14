import { useEffect, useMemo, useState } from 'react'
import type { AccountConfig, Contact, MailboxContext } from '@shared/types'
import { api, errorMessage } from '../api'
import type { ComposeInit } from '../types'
import { ContactDialog } from './ContactDialog'
import { Icon } from './Icons'
import { useToast } from './Toast'
import { Avatar, Spinner } from './ui'

type Props = {
  account: AccountConfig
  mailbox: string
  onCompose: (init: ComposeInit) => void
}

export function ContactsView({ account, mailbox, onCompose }: Props) {
  const context: MailboxContext = { accountId: account.id, mailbox }
  const { push } = useToast()
  const [contacts, setContacts] = useState<Contact[]>([])
  const [loading, setLoading] = useState(true)
  const [query, setQuery] = useState('')
  const [selectedId, setSelectedId] = useState<string | null>(null)
  const [dialog, setDialog] = useState<{ contact: Contact | null } | null>(null)

  useEffect(() => {
    let alive = true
    setLoading(true)
    setSelectedId(null)
    api
      .listContacts(context)
      .then((result) => {
        if (alive) setContacts(result)
      })
      .catch((error) => {
        if (alive) push(errorMessage(error), 'error')
      })
      .finally(() => {
        if (alive) setLoading(false)
      })
    return () => {
      alive = false
    }
  }, [account.id, mailbox])

  const filtered = useMemo(() => {
    const needle = query.trim().toLowerCase()
    if (!needle) return contacts
    return contacts.filter(
      (contact) =>
        contact.displayName.toLowerCase().includes(needle) ||
        contact.companyName.toLowerCase().includes(needle) ||
        contact.emailAddresses.some((item) => item.address.toLowerCase().includes(needle))
    )
  }, [contacts, query])

  const selected = filtered.find((contact) => contact.id === selectedId) ?? null

  const handleSaved = (saved: Contact, created: boolean) => {
    setContacts((current) => {
      const next = created
        ? [...current, saved]
        : current.map((item) => (item.id === saved.id ? saved : item))
      return next.sort((a, b) => (a.displayName || '').localeCompare(b.displayName || ''))
    })
    setSelectedId(saved.id)
    push(created ? 'Contact created' : 'Contact saved')
  }

  const removeContact = async () => {
    if (!selected) return
    const label = selected.displayName || selected.emailAddresses[0]?.address || 'this contact'
    if (!window.confirm(`Delete ${label}? This removes it from the mailbox's contacts.`)) return
    try {
      await api.deleteContact(context, selected.id)
      setContacts((current) => current.filter((item) => item.id !== selected.id))
      setSelectedId(null)
      push('Contact deleted')
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  return (
    <div className="contacts">
      <section className="list-pane" style={{ borderRight: '1px solid var(--border)' }}>
        <div className="list-head" style={{ display: 'flex', gap: 8 }}>
          <input
            className="input"
            placeholder="Search contacts"
            value={query}
            onChange={(event) => setQuery(event.target.value)}
          />
          <button
            type="button"
            className="btn small"
            onClick={() => setDialog({ contact: null })}
            title="Add a contact to this mailbox"
          >
            <Icon name="plus" size={14} /> New
          </button>
        </div>
        <div className="message-list">
          {loading ? <Spinner label="Loading contacts…" /> : null}
          {!loading && !filtered.length ? (
            <div className="empty-state">
              <Icon name="contacts" size={28} />
              <strong>{query ? 'No matches' : 'No contacts'}</strong>
              <span>
                {query
                  ? 'Try another name or address.'
                  : 'Add a contact with New, or one saved in Outlook will appear here.'}
              </span>
            </div>
          ) : null}
          {filtered.map((contact) => (
            <button
              key={contact.id}
              type="button"
              className={`contact-row ${selectedId === contact.id ? 'active' : ''}`}
              onClick={() => setSelectedId(contact.id)}
            >
              <Avatar name={contact.displayName || contact.emailAddresses[0]?.address || '?'} size={34} />
              <span style={{ minWidth: 0, flex: 1 }}>
                <span className="contact-name" style={{ display: 'block' }}>
                  {contact.displayName || contact.emailAddresses[0]?.address}
                </span>
                <span className="contact-sub" style={{ display: 'block' }}>
                  {contact.emailAddresses[0]?.address ?? contact.companyName}
                </span>
              </span>
            </button>
          ))}
        </div>
      </section>

      <section className="contact-card">
        {!selected ? (
          <div className="empty-state" style={{ height: '100%' }}>
            <Icon name="contacts" size={32} />
            <strong>Select a contact</strong>
            <span>Contact details, edit and delete, plus a shortcut to email them.</span>
          </div>
        ) : (
          <>
            <div className="contact-hero">
              <Avatar name={selected.displayName || selected.emailAddresses[0]?.address || '?'} size={64} />
              <div style={{ minWidth: 0 }}>
                <h2>{selected.displayName || selected.emailAddresses[0]?.address}</h2>
                <div className="muted">
                  {[selected.jobTitle, selected.companyName].filter(Boolean).join(' · ') || 'Contact'}
                </div>
              </div>
              <div className="spacer" />
              <button type="button" className="btn small ghost" onClick={() => setDialog({ contact: selected })}>
                Edit
              </button>
              <button type="button" className="btn small ghost danger" onClick={removeContact}>
                <Icon name="trash" size={14} /> Delete
              </button>
              {selected.emailAddresses[0] ? (
                <button
                  type="button"
                  className="btn primary"
                  onClick={() => onCompose({ mode: 'new', to: [selected.emailAddresses[0]!.address] })}
                >
                  <Icon name="mail" size={15} /> New message
                </button>
              ) : null}
            </div>

            <dl className="detail-grid">
              {selected.emailAddresses.map((email) => (
                <div key={email.address} style={{ display: 'contents' }}>
                  <dt>Email</dt>
                  <dd>
                    <button
                      type="button"
                      className="btn small ghost"
                      style={{ padding: 0 }}
                      onClick={() => onCompose({ mode: 'new', to: [email.address] })}
                    >
                      {email.address}
                    </button>
                  </dd>
                </div>
              ))}
              {selected.businessPhones.length ? (
                <>
                  <dt>Business</dt>
                  <dd>{selected.businessPhones.join(', ')}</dd>
                </>
              ) : null}
              {selected.mobilePhone ? (
                <>
                  <dt>Mobile</dt>
                  <dd>{selected.mobilePhone}</dd>
                </>
              ) : null}
              {selected.companyName ? (
                <>
                  <dt>Company</dt>
                  <dd>{selected.companyName}</dd>
                </>
              ) : null}
              {selected.jobTitle ? (
                <>
                  <dt>Title</dt>
                  <dd>{selected.jobTitle}</dd>
                </>
              ) : null}
            </dl>
          </>
        )}
      </section>

      {dialog ? (
        <ContactDialog
          context={context}
          contact={dialog.contact}
          onClose={() => setDialog(null)}
          onSaved={(saved) => handleSaved(saved, dialog.contact === null)}
        />
      ) : null}
    </div>
  )
}
