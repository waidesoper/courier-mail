import { useEffect, useRef, useState } from 'react'
import type {
  AccountConfig,
  AppConfig,
  MailFolder,
  MailTemplate,
  QuickAction,
  SignatureMode,
  SignatureSet
} from '@shared/types'
import { normalizeShortcut, shortcutProblem } from '@shared/shortcut'
import { api, errorMessage } from '../api'
import { endpointLabel, endpointUrl, parseRecipients, sanitizeEmailHtml, signatureToHtml } from '../utils'
import { Icon } from './Icons'
import { useToast } from './Toast'
import { Avatar } from './ui'

type Props = {
  config: AppConfig
  activeAccount: AccountConfig | null
  welcome?: boolean
  onConfigChange: (config: AppConfig) => void
}

const QUICK_PLACEHOLDERS =
  '{{subject}}, {{from}}, {{fromName}}, {{to}}, {{cc}}, {{received}}, {{preview}}, {{body}}, {{folder}}, {{id}}, {{conversationId}}, {{webLink}}, {{mailbox}}'

const PERMISSIONS = [
  'User.Read',
  'Mail.ReadWrite',
  'Mail.Send',
  'Calendars.ReadWrite',
  'Contacts.ReadWrite',
  'Tasks.ReadWrite',
  'MailboxSettings.ReadWrite',
  'Mail.ReadWrite.Shared',
  'Mail.Send.Shared',
  'Calendars.ReadWrite.Shared',
  'Contacts.ReadWrite.Shared'
]

/** The tenant-wide admin consent URL, matching what the background build uses. */
function adminConsentUrl(clientId: string, tenant: string, redirect: string): string {
  const params = new URLSearchParams({ client_id: clientId.trim() })
  if (redirect) params.set('redirect_uri', redirect)
  const authority = `https://login.microsoftonline.com/${(tenant || '').trim() || 'organizations'}`
  return `${authority}/v2.0/adminconsent?${params.toString()}`
}

/**
 * The single key a quick action listens on. It is saved when the field loses focus, and it goes back
 * to the stored key when the new one is not usable, so the field never shows a key that is not live.
 */
function ShortcutField({ action, onSave }: { action: QuickAction; onSave: (key: string) => Promise<boolean> }) {
  const { push } = useToast()
  const [draft, setDraft] = useState(action.shortcut)

  useEffect(() => setDraft(action.shortcut), [action.shortcut])

  const commit = async () => {
    const problem = shortcutProblem(draft)
    if (problem) {
      push(problem, 'error')
      setDraft(action.shortcut)
      return
    }
    const key = normalizeShortcut(draft)
    if (key === action.shortcut) {
      setDraft(key)
      return
    }
    if (!(await onSave(key))) setDraft(action.shortcut)
  }

  return (
    <input
      className="input shortcut-input"
      value={draft}
      maxLength={1}
      spellCheck={false}
      placeholder="–"
      aria-label={`Keyboard shortcut for ${action.name}`}
      title="One letter or digit, pressed while a message is open. Empty means no shortcut."
      onChange={(event) => setDraft(event.target.value)}
      onBlur={() => void commit()}
      onKeyDown={(event) => {
        if (event.key === 'Enter') event.currentTarget.blur()
      }}
    />
  )
}

export function SettingsView({ config, activeAccount, welcome, onConfigChange }: Props) {
  const { push } = useToast()
  const [clientId, setClientId] = useState(config.clientId)
  const [tenant, setTenant] = useState(config.tenant)
  const signatureEditor = useRef<HTMLDivElement>(null)
  const [signatureMode, setSignatureMode] = useState<SignatureMode>('new')
  const signatureDrafts = useRef<SignatureSet>({ ...config.signatures })
  const [quickName, setQuickName] = useState('')
  const [quickForward, setQuickForward] = useState('')
  const [quickFolder, setQuickFolder] = useState('')
  const [quickUrl, setQuickUrl] = useState('')
  const [quickMethod, setQuickMethod] = useState<'GET' | 'POST'>('POST')
  const [quickBody, setQuickBody] = useState('')
  const [quickShortcut, setQuickShortcut] = useState('')
  const [folderGroups, setFolderGroups] = useState<
    Array<{ mailbox: string; label: string; folders: MailFolder[] }>
  >([])
  const [savingQuick, setSavingQuick] = useState(false)
  const templateEditor = useRef<HTMLDivElement>(null)
  const [templateName, setTemplateName] = useState('')
  const [templateSubject, setTemplateSubject] = useState('')
  const [editingTemplateId, setEditingTemplateId] = useState<string | null>(null)
  const [savingTemplate, setSavingTemplate] = useState(false)
  const [signingIn, setSigningIn] = useState(false)
  const [mailboxInput, setMailboxInput] = useState('')
  const [sendAsInput, setSendAsInput] = useState('')
  const [sendAsName, setSendAsName] = useState('')
  const [trustedInput, setTrustedInput] = useState('')
  const [busy, setBusy] = useState<string | null>(null)
  const [redirectUri, setRedirectUri] = useState('')

  useEffect(() => {
    api
      .getRedirectUri()
      .then(setRedirectUri)
      .catch(() => undefined)
  }, [])

  useEffect(() => {
    setClientId(config.clientId)
    setTenant(config.tenant)
  }, [config.clientId, config.tenant])

  // Saved signatures replace the drafts; switching tabs only swaps what the editor shows.
  useEffect(() => {
    signatureDrafts.current = { ...config.signatures }
    if (signatureEditor.current) {
      signatureEditor.current.innerHTML = signatureToHtml(config.signatures[signatureMode])
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [config.signatures])

  useEffect(() => {
    if (signatureEditor.current) {
      signatureEditor.current.innerHTML = signatureToHtml(signatureDrafts.current[signatureMode])
    }
  }, [signatureMode])

  const sharedMailboxKey = activeAccount?.sharedMailboxes.map((item) => item.address).join('|') ?? ''

  useEffect(() => {
    const accountId = activeAccount?.id
    if (!accountId) {
      setFolderGroups([])
      return
    }
    let alive = true
    const addresses = ['', ...(sharedMailboxKey ? sharedMailboxKey.split('|') : [])]
    void Promise.all(
      addresses.map(async (address) => {
        try {
          const folders = await api.listFolders({ accountId, mailbox: address })
          return {
            mailbox: address,
            label: address || 'Your mailbox',
            folders: folders.filter(
              (folder) => folder.wellKnown !== 'drafts' && folder.wellKnown !== 'outbox'
            )
          }
        } catch {
          return { mailbox: address, label: address || 'Your mailbox', folders: [] as MailFolder[] }
        }
      })
    ).then((groups) => {
      if (alive) setFolderGroups(groups.filter((group) => group.folders.length))
    })
    return () => {
      alive = false
    }
  }, [activeAccount?.id, sharedMailboxKey])

  const addQuickAction = async () => {
    if (!activeAccount) return
    const recipients = parseRecipients(quickForward)
    let mailbox = ''
    let folderId: string | null = null
    let folderName = ''
    if (quickFolder) {
      try {
        const parsed = JSON.parse(quickFolder) as [string, string]
        mailbox = parsed[0] ?? ''
        folderId = parsed[1] ?? null
        folderName =
          folderGroups
            .find((group) => group.mailbox === mailbox)
            ?.folders.find((folder) => folder.id === folderId)?.displayName ?? ''
      } catch {
        folderId = null
      }
    }
    const problem = shortcutProblem(quickShortcut)
    if (problem) {
      push(problem, 'error')
      return
    }
    const shortcut = normalizeShortcut(quickShortcut)
    const clash = config.quickActions.find((item) => item.shortcut === shortcut)
    if (shortcut && clash) {
      push(`${shortcut.toUpperCase()} already runs “${clash.name}”. Pick another key.`, 'error')
      return
    }
    const url = quickUrl.trim()
    const endpoint = url ? endpointUrl(url) : null
    if (url && (!endpoint || (endpoint.protocol !== 'https:' && endpoint.protocol !== 'http:'))) {
      push('Enter a full endpoint URL starting with https://, for example https://example.com/hook.', 'error')
      return
    }
    if (!recipients.length && !folderId && !url) {
      push('Add a recipient to forward to, a folder to move to, or an endpoint URL.', 'error')
      return
    }
    if (endpoint) {
      // Chrome only grants a host permission from a click like this one, so ask while we still can.
      try {
        const granted = await chrome.permissions.request({
          origins: [`${endpoint.protocol}//${endpoint.hostname}/*`]
        })
        if (!granted) {
          push(`Courier needs permission to call ${endpoint.hostname}. Nothing was saved.`, 'error')
          return
        }
      } catch (error) {
        push(errorMessage(error), 'error')
        return
      }
    }
    const fallbackName =
      [
        recipients.length ? 'Forward message' : '',
        folderId ? 'File message' : '',
        url ? 'Send to endpoint' : ''
      ]
        .filter(Boolean)
        .join(' + ') || 'Quick action'
    setSavingQuick(true)
    try {
      const updated = await api.saveQuickAction({
        id: crypto.randomUUID(),
        name: quickName.trim() || fallbackName,
        forwardTo: recipients.map((item) => item.address),
        mailbox,
        folderId,
        folderName,
        url,
        method: quickMethod,
        body: url && quickMethod === 'POST' ? quickBody : '',
        shortcut
      })
      onConfigChange(updated)
      setQuickName('')
      setQuickForward('')
      setQuickFolder('')
      setQuickUrl('')
      setQuickBody('')
      setQuickShortcut('')
      push('Quick action saved')
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setSavingQuick(false)
    }
  }

  /** Saves one action's shortcut. Returns false when the key is already taken by another action. */
  const changeQuickShortcut = async (action: QuickAction, key: string): Promise<boolean> => {
    const clash = config.quickActions.find((item) => item.id !== action.id && item.shortcut === key)
    if (key && clash) {
      push(`${key.toUpperCase()} already runs “${clash.name}”. Pick another key.`, 'error')
      return false
    }
    try {
      onConfigChange(await api.saveQuickAction({ ...action, shortcut: key }))
      push(key ? `${key.toUpperCase()} now runs “${action.name}”` : `“${action.name}” has no shortcut`)
      return true
    } catch (error) {
      push(errorMessage(error), 'error')
      return false
    }
  }

  const removeQuickAction = async (id: string) => {
    try {
      onConfigChange(await api.removeQuickAction(id))
      push('Quick action removed')
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const resetTemplateForm = () => {
    setEditingTemplateId(null)
    setTemplateName('')
    setTemplateSubject('')
    if (templateEditor.current) templateEditor.current.innerHTML = ''
  }

  const startEditTemplate = (template: MailTemplate) => {
    setEditingTemplateId(template.id)
    setTemplateName(template.name)
    setTemplateSubject(template.subject)
    if (templateEditor.current) templateEditor.current.innerHTML = sanitizeEmailHtml(template.body)
  }

  const saveTemplate = async () => {
    const name = templateName.trim()
    const text = (templateEditor.current?.textContent ?? '').trim()
    if (!name) {
      push('Give the template a name.', 'error')
      return
    }
    if (!text) {
      push('Write some body text for the template.', 'error')
      return
    }
    setSavingTemplate(true)
    try {
      const updated = await api.saveTemplate({
        id: editingTemplateId ?? crypto.randomUUID(),
        name,
        subject: templateSubject.trim(),
        body: sanitizeEmailHtml(templateEditor.current?.innerHTML ?? '')
      })
      onConfigChange(updated)
      push(editingTemplateId ? 'Template updated' : 'Template saved')
      resetTemplateForm()
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setSavingTemplate(false)
    }
  }

  const deleteTemplate = async (id: string) => {
    try {
      onConfigChange(await api.removeTemplate(id))
      if (editingTemplateId === id) resetTemplateForm()
      push('Template removed')
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const formatTemplate = (command: string) => {
    templateEditor.current?.focus()
    document.execCommand(command)
  }

  const formatSignature = (command: string) => {
    signatureEditor.current?.focus()
    document.execCommand(command)
  }

  const captureSignatureDraft = () => {
    if (signatureEditor.current) {
      signatureDrafts.current = {
        ...signatureDrafts.current,
        [signatureMode]: signatureEditor.current.innerHTML
      }
    }
  }

  const switchSignatureMode = (mode: SignatureMode) => {
    if (mode === signatureMode) return
    captureSignatureDraft()
    setSignatureMode(mode)
  }

  const saveSignature = async () => {
    captureSignatureDraft()
    setBusy('signature')
    try {
      const clean = (html: string) => sanitizeEmailHtml(html).trim()
      const signatures: SignatureSet = {
        new: clean(signatureDrafts.current.new),
        reply: clean(signatureDrafts.current.reply),
        forward: clean(signatureDrafts.current.forward)
      }
      onConfigChange(await api.saveConfig({ signature: signatures.new, signatures }))
      push('Signatures saved')
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setBusy(null)
    }
  }

  const run = async (label: string, action: () => Promise<AppConfig>) => {
    setBusy(label)
    try {
      onConfigChange(await action())
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setBusy(null)
    }
  }

  const addTrustedSender = () => {
    const entry = trustedInput.trim().toLowerCase()
    if (!entry.includes('@')) {
      push('Enter an email address, or a whole domain as @example.com.', 'error')
      return
    }
    if (config.trustedSenders.includes(entry)) {
      push('That sender is already trusted.')
      return
    }
    setTrustedInput('')
    void run('trusted', () => api.saveConfig({ trustedSenders: [...config.trustedSenders, entry] }))
  }

  const removeTrustedSender = (entry: string) => {
    void run('trusted', () =>
      api.saveConfig({ trustedSenders: config.trustedSenders.filter((item) => item !== entry) })
    )
  }

  const saveRegistration = async () => {
    setBusy('registration')
    try {
      const updated = await api.saveConfig({ clientId: clientId.trim(), tenant: tenant.trim() || 'organizations' })
      onConfigChange(updated)
      push('Application settings saved')
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setBusy(null)
    }
  }

  const signIn = async () => {
    const enteredClientId = clientId.trim()
    if (!enteredClientId) {
      push('Add your Entra application (client) ID first.', 'error')
      return
    }
    setSigningIn(true)
    try {
      // Signing in reads the application settings from extension storage, so persist what was
      // just typed first. This keeps first-run onboarding to a single step.
      const enteredTenant = tenant.trim() || 'organizations'
      if (enteredClientId !== config.clientId || enteredTenant !== config.tenant) {
        onConfigChange(await api.saveConfig({ clientId: enteredClientId, tenant: enteredTenant }))
      }
      const updated = await api.signIn()
      onConfigChange(updated)
      push('Signed in to Microsoft 365')
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setSigningIn(false)
    }
  }

  const signOut = async (account: AccountConfig) => {
    if (
      !window.confirm(
        `Sign out ${account.address}? The stored sign-in tokens will be removed. The delegated mailboxes, send-as addresses and pinned folders you added are kept for the next sign-in.`
      )
    ) {
      return
    }
    await run('signout', () => api.signOut(account.id))
    push('Signed out')
  }

  const addMailbox = async () => {
    if (!activeAccount) return
    const address = mailboxInput.trim()
    if (!address) return
    setBusy('mailbox')
    try {
      const updated = await api.addMailbox(activeAccount.id, address)
      onConfigChange(updated)
      setMailboxInput('')
      push(`${address} added to delegated mailboxes`)
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setBusy(null)
    }
  }

  const addSendAs = async () => {
    if (!activeAccount) return
    const address = sendAsInput.trim()
    if (!address) return
    setBusy('sendas')
    try {
      const updated = await api.addSendAs(activeAccount.id, address, sendAsName)
      onConfigChange(updated)
      setSendAsInput('')
      setSendAsName('')
      push(`${address} added to Send as identities`)
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setBusy(null)
    }
  }

  return (
    <div className="settings">
      <div className="settings-inner">
        {welcome ? (
          <div className="welcome">
            <div className="welcome-badge">
              <Icon name="mail" size={22} />
            </div>
            <div>
              <h1>Welcome to Courier</h1>
              <p>
                Microsoft 365 mail, calendar and contacts with delegated mailboxes and send-as. Two setup steps: register
                an Entra application, then sign in.
              </p>
            </div>
          </div>
        ) : null}

        <div>
          <h1 className="page-title">Settings</h1>
          <p className="hint" style={{ margin: 0 }}>
            Everything stays in this browser profile. Sign-in tokens are kept in the extension’s local storage and
            never leave it except to call Microsoft Graph.
          </p>
        </div>

        <section className="card">
          <div className="card-head">
            <div>
              <h2>Microsoft Entra application</h2>
              <p className="hint" style={{ margin: 0 }}>
                Courier connects directly to Microsoft Graph using your own app registration, so no third party ever sees
                your mail.
              </p>
            </div>
          </div>

          <div className="row wrap" style={{ gap: 10 }}>
            <label style={{ flex: 1, minWidth: 240, fontSize: 12.5, fontWeight: 600, color: 'var(--text-2)' }}>
              Application (client) ID
              <input
                className="input"
                value={clientId}
                placeholder="00000000-0000-0000-0000-000000000000"
                onChange={(event) => setClientId(event.target.value)}
              />
            </label>
            <label style={{ width: 190, fontSize: 12.5, fontWeight: 600, color: 'var(--text-2)' }}>
              Directory (tenant)
              <input
                className="input"
                value={tenant}
                placeholder="organizations"
                onChange={(event) => setTenant(event.target.value)}
              />
            </label>
          </div>

          <div style={{ marginTop: 12 }}>
            <div className="hint" style={{ marginBottom: 5 }}>
              Redirect URI to register under Authentication → Add a platform →{' '}
              <strong>Single-page application</strong>:
            </div>
            <div className="copy-row">
              <code>{redirectUri || 'Loading…'}</code>
              <button
                type="button"
                className="btn small ghost"
                disabled={!redirectUri}
                onClick={() => {
                  navigator.clipboard.writeText(redirectUri).then(
                    () => push('Redirect URI copied'),
                    () => push('Could not copy to the clipboard', 'error')
                  )
                }}
              >
                Copy
              </button>
            </div>
            <div className="hint" style={{ marginTop: 6 }}>
              This URI contains the ID of the loaded extension, so load the extension before registering it. It stays
              the same for a given install location unless the folder moves or a published build replaces it.
            </div>
          </div>

          <div style={{ marginTop: 12 }}>
            <div className="hint" style={{ marginBottom: 4 }}>
              Delegated Microsoft Graph permissions to add and consent to:
            </div>
            <ul className="perms">
              {PERMISSIONS.map((permission) => (
                <li key={permission}>
                  <span className="mono">{permission}</span>
                </li>
              ))}
            </ul>
            <div className="hint" style={{ marginTop: 6 }}>
              The <span className="mono">.Shared</span> scopes are required for delegated mailboxes and send-as. A tenant
              administrator may need to grant admin consent.
            </div>
            <div className="hint" style={{ marginTop: 4 }}>
              Microsoft Graph has no shared variant of <span className="mono">MailboxSettings</span>, so Outlook category
              suggestions come from your own mailbox only.
            </div>
          </div>

          {clientId.trim() ? (
            <div style={{ marginTop: 12 }}>
              <div className="hint" style={{ marginBottom: 5 }}>
                Admin consent link — send this to a tenant administrator if sign-in or mail loading stops with{' '}
                <span className="mono">AADSTS65001</span>:
              </div>
              <div className="copy-row">
                <code>{adminConsentUrl(clientId, tenant, redirectUri)}</code>
                <button
                  type="button"
                  className="btn small ghost"
                  onClick={() => {
                    navigator.clipboard.writeText(adminConsentUrl(clientId, tenant, redirectUri)).then(
                      () => push('Admin consent link copied'),
                      () => push('Could not copy to the clipboard', 'error')
                    )
                  }}
                >
                  Copy
                </button>
              </div>
            </div>
          ) : null}

          <div className="row" style={{ marginTop: 14 }}>
            <button type="button" className="btn primary" onClick={saveRegistration} disabled={busy === 'registration'}>
              {busy === 'registration' ? 'Saving…' : 'Save application settings'}
            </button>
            <button type="button" className="btn" onClick={signIn} disabled={signingIn || !clientId.trim()}>
              <Icon name="signout" size={15} />
              {signingIn ? 'Waiting for sign-in…' : config.accounts.length ? 'Add another account' : 'Sign in with Microsoft'}
            </button>
          </div>
        </section>

        <section className="card">
          <div className="card-head">
            <div>
              <h2>Accounts</h2>
              <p className="hint" style={{ margin: 0 }}>
                Sign in as many Microsoft 365 accounts as you need.
              </p>
            </div>
          </div>
          {!config.accounts.length ? (
            <div className="hint">No accounts yet. Sign in above to get started.</div>
          ) : null}
          {config.accounts.map((account) => (
            <div className="account-row" key={account.id}>
              <Avatar name={account.displayName || account.address} size={36} />
              <div style={{ minWidth: 0, flex: 1 }}>
                <div className="account-name">{account.displayName || account.address}</div>
                <div className="account-address">{account.address}</div>
              </div>
              {account.id === config.activeAccountId ? <span className="tag">Active</span> : null}
              {account.id !== config.activeAccountId ? (
                <button
                  type="button"
                  className="btn small ghost"
                  onClick={() => run('switch', () => api.saveConfig({ activeAccountId: account.id }))}
                  disabled={busy === 'switch'}
                >
                  Use
                </button>
              ) : null}
              <button
                type="button"
                className="btn small ghost danger"
                onClick={() => signOut(account)}
                disabled={busy === 'signout'}
              >
                Sign out
              </button>
            </div>
          ))}
        </section>

        <section className="card">
          <div className="card-head">
            <div>
              <h2>Trusted senders</h2>
              <p className="hint" style={{ margin: 0 }}>
                Images from these senders load automatically; everything else stays blocked until you click
                Show images. Add one address, or a whole domain as <span className="mono">@example.com</span>.
              </p>
            </div>
          </div>
          <div className="row" style={{ gap: 8 }}>
            <input
              className="input"
              placeholder="billing@contoso.com or @contoso.com"
              value={trustedInput}
              onChange={(event) => setTrustedInput(event.target.value)}
              onKeyDown={(event) => {
                if (event.key === 'Enter') addTrustedSender()
              }}
            />
            <button type="button" className="btn" onClick={addTrustedSender} disabled={busy === 'trusted'}>
              Add
            </button>
          </div>
          <div style={{ marginTop: 10 }}>
            {!config.trustedSenders.length ? (
              <div className="hint">No trusted senders yet. You can also click "Always trust this sender" above a message.</div>
            ) : null}
            {config.trustedSenders.map((entry) => (
              <div className="identity-row" key={entry}>
                <Icon name="shield" size={16} />
                <span className="mono" style={{ flex: 1 }}>
                  {entry}
                </span>
                <button
                  type="button"
                  className="btn small ghost danger"
                  onClick={() => removeTrustedSender(entry)}
                  disabled={busy === 'trusted'}
                >
                  Remove
                </button>
              </div>
            ))}
          </div>
        </section>

        {activeAccount ? (
          <>
            <section className="card">
              <div className="card-head">
                <div>
                  <h2>Delegated mailboxes</h2>
                  <p className="hint" style={{ margin: 0 }}>
                    Shared mailboxes and mailboxes you have Full Access to as {activeAccount.address}. Microsoft Graph
                    cannot list them, so add each address you use.
                  </p>
                </div>
              </div>
              <div className="row" style={{ gap: 8 }}>
                <input
                  className="input"
                  placeholder="shared@contoso.com"
                  value={mailboxInput}
                  onChange={(event) => setMailboxInput(event.target.value)}
                  onKeyDown={(event) => {
                    if (event.key === 'Enter') void addMailbox()
                  }}
                />
                <button type="button" className="btn" onClick={addMailbox} disabled={busy === 'mailbox'}>
                  {busy === 'mailbox' ? 'Verifying…' : 'Verify & add'}
                </button>
              </div>
              <div style={{ marginTop: 10 }}>
                {!activeAccount.sharedMailboxes.length ? (
                  <div className="hint">No delegated mailboxes yet.</div>
                ) : null}
                {activeAccount.sharedMailboxes.map((mailbox) => (
                  <div className="identity-row" key={mailbox.address}>
                    <Icon name="inbox" size={16} />
                    <span className="mono" style={{ flex: 1 }}>
                      {mailbox.address}
                    </span>
                    <button
                      type="button"
                      className="btn small ghost danger"
                      onClick={() => run('removeMailbox', () => api.removeMailbox(activeAccount.id, mailbox.address))}
                    >
                      Remove
                    </button>
                  </div>
                ))}
              </div>
              <div className="hint" style={{ marginTop: 10 }}>
                Requires <span className="mono">Mail.ReadWrite.Shared</span>,{' '}
                <span className="mono">Calendars.ReadWrite.Shared</span> and{' '}
                <span className="mono">Contacts.ReadWrite.Shared</span>, plus Exchange Full Access (or folder-level
                delegation) granted to your account.
              </div>
            </section>

            <section className="card">
              <div className="card-head">
                <div>
                  <h2>Send as</h2>
                  <p className="hint" style={{ margin: 0 }}>
                    Extra addresses you may send from without opening a mailbox — distribution lists, resources or another
                    user's address. Exchange decides between Send As and Send on Behalf from the permissions it granted
                    you.
                  </p>
                </div>
              </div>
              <div className="row wrap" style={{ gap: 8 }}>
                <input
                  className="input"
                  style={{ flex: 2, minWidth: 200 }}
                  placeholder="support@contoso.com"
                  value={sendAsInput}
                  onChange={(event) => setSendAsInput(event.target.value)}
                  onKeyDown={(event) => {
                    if (event.key === 'Enter') void addSendAs()
                  }}
                />
                <input
                  className="input"
                  style={{ flex: 1, minWidth: 140 }}
                  placeholder="Display name (optional)"
                  value={sendAsName}
                  onChange={(event) => setSendAsName(event.target.value)}
                />
                <button type="button" className="btn" onClick={addSendAs} disabled={busy === 'sendas'}>
                  Add
                </button>
              </div>
              <div style={{ marginTop: 10 }}>
                {!activeAccount.sendAsIdentities.length ? (
                  <div className="hint">No extra send-as identities.</div>
                ) : null}
                {activeAccount.sendAsIdentities.map((identity) => (
                  <div className="identity-row" key={identity.address}>
                    <Icon name="send" size={16} />
                    <span style={{ flex: 1, minWidth: 0 }}>
                      <span style={{ display: 'block' }}>{identity.displayName}</span>
                      <span className="mono muted">{identity.address}</span>
                    </span>
                    <button
                      type="button"
                      className="btn small ghost danger"
                      onClick={() => run('removeSendAs', () => api.removeSendAs(activeAccount.id, identity.address))}
                    >
                      Remove
                    </button>
                  </div>
                ))}
              </div>
            </section>
          </>
        ) : null}

        {activeAccount ? (
          <section className="card">
            <div className="card-head">
              <div>
                <h2>Quick actions</h2>
                <p className="hint" style={{ margin: 0 }}>
                  One-click jobs on the message you have open: forward it to fixed recipients, file it in a folder
                  and/or call an http(s) endpoint with the message&rsquo;s fields filled into the URL and body. Run
                  them from the lightning button in the reading pane.
                </p>
              </div>
            </div>

            {config.quickActions.length ? (
              <div style={{ marginBottom: 12 }}>
                {config.quickActions.map((action) => (
                  <div className="identity-row" key={action.id}>
                    <Icon name="bolt" size={16} />
                    <span style={{ flex: 1, minWidth: 0 }}>
                      <span style={{ display: 'block' }}>{action.name}</span>
                      <span className="mono muted">
                        {[
                          action.forwardTo.length ? `forward to ${action.forwardTo.join(', ')}` : '',
                          action.folderId ? `move to ${action.folderName || 'folder'}` : '',
                          action.url ? endpointLabel(action.method, action.url) : ''
                        ]
                          .filter(Boolean)
                          .join(' · ')}
                      </span>
                    </span>
                    <ShortcutField
                      key={`${action.id}:${action.shortcut}`}
                      action={action}
                      onSave={(key) => changeQuickShortcut(action, key)}
                    />
                    <button
                      type="button"
                      className="btn small ghost danger"
                      onClick={() => void removeQuickAction(action.id)}
                    >
                      Remove
                    </button>
                  </div>
                ))}
              </div>
            ) : (
              <div className="hint" style={{ marginBottom: 12 }}>
                No quick actions yet. Add one below, for example forward to accounts and file under Accounts.
              </div>
            )}

            <div className="row wrap" style={{ gap: 8 }}>
              <input
                className="input"
                style={{ flex: 1, minWidth: 150 }}
                placeholder="Name (e.g. Forward to accounts)"
                value={quickName}
                onChange={(event) => setQuickName(event.target.value)}
              />
              <input
                className="input"
                style={{ flex: 1, minWidth: 200 }}
                placeholder="Forward to (a@example.com; b@example.com)"
                value={quickForward}
                onChange={(event) => setQuickForward(event.target.value)}
              />
              <select
                className="input"
                style={{ flex: 1, minWidth: 170 }}
                value={quickFolder}
                onChange={(event) => setQuickFolder(event.target.value)}
              >
                <option value="">Don’t move</option>
                {folderGroups.map((group) => (
                  <optgroup key={group.mailbox || 'self'} label={group.label}>
                    {group.folders.map((folder) => (
                      <option key={`${group.mailbox}|${folder.id}`} value={JSON.stringify([group.mailbox, folder.id])}>
                        {folder.displayName}
                      </option>
                    ))}
                  </optgroup>
                ))}
              </select>
            </div>
            <div className="row wrap" style={{ gap: 8, marginTop: 8 }}>
              <input
                className="input"
                style={{ flex: 2, minWidth: 240 }}
                placeholder={'Endpoint URL (optional) — https://example.com/hook?subject={{subject}}'}
                value={quickUrl}
                onChange={(event) => setQuickUrl(event.target.value)}
                spellCheck={false}
              />
                              <select
                className="input"
                style={{ width: 96 }}
                aria-label="Endpoint method"
                value={quickMethod}
                onChange={(event) => setQuickMethod(event.target.value === 'GET' ? 'GET' : 'POST')}
              >
                <option value="POST">POST</option>
                <option value="GET">GET</option>
              </select>
              <input
                className="input shortcut-input"
                style={{ width: 130 }}
                placeholder="Shortcut key"
                aria-label="Shortcut key"
                maxLength={1}
                spellCheck={false}
                value={quickShortcut}
                onChange={(event) => setQuickShortcut(event.target.value)}
              />
            </div>
            {quickMethod === 'POST' ? (
              <textarea
                className="input mono"
                style={{ marginTop: 8, minHeight: 76, resize: 'vertical' }}
                placeholder={'POST body (optional), for example {"subject": "{{subject}}", "from": "{{from}}"}'}
                value={quickBody}
                onChange={(event) => setQuickBody(event.target.value)}
                spellCheck={false}
              />
            ) : null}
            <div className="row" style={{ marginTop: 8 }}>
              <button type="button" className="btn" onClick={addQuickAction} disabled={savingQuick}>
                {savingQuick ? 'Saving…' : 'Add action'}
              </button>
            </div>
            <div className="hint" style={{ marginTop: 8 }}>
              A shortcut is one key — a letter or a digit — pressed while a message is open. E, F, R,
              U, J and K are already used by the mail list. Change a key in the box next to its action.
            </div>
            <div className="hint" style={{ marginTop: 8 }}>
              Placeholders: {QUICK_PLACEHOLDERS}. They are URL-encoded in the URL (add |raw to send one as-is);
              in a POST body they go in untouched, so use |json inside JSON strings, for example{' '}
              {'{"subject": "{{subject|json}}"}'}.
            </div>
            <div className="hint" style={{ marginTop: 6 }}>
              The endpoint is called before any forward or folder move, so a failed call leaves the message
              untouched. Chrome asks for access to the endpoint&rsquo;s host the first time you add an action on
              it. A folder move only runs when the message is in the folder&rsquo;s mailbox.
            </div>
          </section>
        ) : null}

        <section className="card">
          <div className="card-head">
            <div>
              <h2>Mail templates</h2>
              <p className="hint" style={{ margin: 0 }}>
                Reusable text with an optional subject line. Insert one in any new message, reply or forward
                from the template button in the composer.
              </p>
            </div>
          </div>

          {config.templates.length ? (
            <div style={{ marginBottom: 12 }}>
              {config.templates.map((template) => (
                <div className="identity-row" key={template.id}>
                  <Icon name="template" size={16} />
                  <span style={{ flex: 1, minWidth: 0 }}>
                    <span style={{ display: 'block' }}>{template.name}</span>
                    <span className="mono muted">{template.subject || '(no subject)'}</span>
                  </span>
                  <button
                    type="button"
                    className="btn small ghost"
                    onClick={() => startEditTemplate(template)}
                  >
                    Edit
                  </button>
                  <button
                    type="button"
                    className="btn small ghost danger"
                    onClick={() => void deleteTemplate(template.id)}
                  >
                    Remove
                  </button>
                </div>
              ))}
            </div>
          ) : (
            <div className="hint" style={{ marginBottom: 12 }}>
              No templates yet. Add your first one below.
            </div>
          )}

          <div className="row wrap" style={{ gap: 8, marginBottom: 8 }}>
            <input
              className="input"
              style={{ flex: 1, minWidth: 150 }}
              placeholder="Template name"
              value={templateName}
              onChange={(event) => setTemplateName(event.target.value)}
            />
            <input
              className="input"
              style={{ flex: 2, minWidth: 220 }}
              placeholder="Subject line (optional)"
              value={templateSubject}
              onChange={(event) => setTemplateSubject(event.target.value)}
            />
          </div>

          <div className="hint" style={{ marginBottom: 8 }}>
            Placeholders, filled in when the template is inserted: {'{first name}'} {'{recipient}'}{' '}
            {'{sender}'} {'{me}'} {'{subject}'} {'{date}'} {'{time}'}. Anything else stays as typed.
          </div>

          <div className="signature-editor">
            <div className="editor-toolbar">
              <button type="button" className="icon-btn" title="Bold" onClick={() => formatTemplate('bold')}>
                <Icon name="bold" size={15} />
              </button>
              <button type="button" className="icon-btn" title="Italic" onClick={() => formatTemplate('italic')}>
                <Icon name="italic" size={15} />
              </button>
              <button type="button" className="icon-btn" title="Underline" onClick={() => formatTemplate('underline')}>
                <Icon name="underline" size={15} />
              </button>
              <button
                type="button"
                className="icon-btn"
                title="Bulleted list"
                onClick={() => formatTemplate('insertUnorderedList')}
              >
                <Icon name="bullets" size={15} />
              </button>
              <button
                type="button"
                className="icon-btn"
                title="Numbered list"
                onClick={() => formatTemplate('insertOrderedList')}
              >
                <Icon name="numbered" size={15} />
              </button>
            </div>
            <div
              className="editor"
              ref={templateEditor}
              contentEditable
              suppressContentEditableWarning
              role="textbox"
              aria-multiline="true"
              aria-label="Template body"
              data-placeholder="Template body"
            />
          </div>

          <div className="row" style={{ gap: 8, marginTop: 10 }}>
            <button type="button" className="btn" onClick={() => void saveTemplate()} disabled={savingTemplate}>
              {savingTemplate ? 'Saving…' : editingTemplateId ? 'Save changes' : 'Add template'}
            </button>
            {editingTemplateId ? (
              <button type="button" className="btn ghost" onClick={resetTemplateForm}>
                Cancel
              </button>
            ) : null}
          </div>
        </section>

        <section className="card">
          <div className="card-head">
            <div>
              <h2>Signatures</h2>
              <p className="hint" style={{ margin: 0 }}>
                One signature per composer mode, added as HTML so formatting, links and images you paste in are
                kept. Reply covers reply and reply all. Leave a mode empty to send it without a signature.
              </p>
            </div>
          </div>
          <div className="segmented" role="group" aria-label="Signature mode" style={{ marginBottom: 10 }}>
            {(
              [
                ['new', 'New message'],
                ['reply', 'Reply / reply all'],
                ['forward', 'Forward']
              ] as const
            ).map(([mode, label]) => (
              <button
                key={mode}
                type="button"
                className={signatureMode === mode ? 'active' : undefined}
                onClick={() => switchSignatureMode(mode)}
              >
                {label}
              </button>
            ))}
          </div>
          <div className="signature-editor">
            <div className="editor-toolbar">
              <button type="button" className="icon-btn" title="Bold" onClick={() => formatSignature('bold')}>
                <Icon name="bold" size={15} />
              </button>
              <button type="button" className="icon-btn" title="Italic" onClick={() => formatSignature('italic')}>
                <Icon name="italic" size={15} />
              </button>
              <button
                type="button"
                className="icon-btn"
                title="Underline"
                onClick={() => formatSignature('underline')}
              >
                <Icon name="underline" size={15} />
              </button>
              <button
                type="button"
                className="icon-btn"
                title="Bulleted list"
                onClick={() => formatSignature('insertUnorderedList')}
              >
                <Icon name="bullets" size={15} />
              </button>
              <button
                type="button"
                className="icon-btn"
                title="Numbered list"
                onClick={() => formatSignature('insertOrderedList')}
              >
                <Icon name="numbered" size={15} />
              </button>
              <div className="spacer" />
              <span className="hint">Paste formatted content from another signature or web page</span>
            </div>
            <div
              className="editor"
              ref={signatureEditor}
              contentEditable
              suppressContentEditableWarning
              role="textbox"
              aria-multiline="true"
              aria-label="Signature"
              data-placeholder="Ada Lovelace · Contoso Ltd"
            />
          </div>
          <div className="row" style={{ marginTop: 10 }}>
            <button type="button" className="btn primary" disabled={busy === 'signature'} onClick={saveSignature}>
              {busy === 'signature' ? 'Saving…' : 'Save signatures'}
            </button>
          </div>
        </section>
      </div>
    </div>
  )
}
