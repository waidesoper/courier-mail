import { useEffect, useMemo, useState } from 'react'
import type { AccountConfig, AppConfig } from '@shared/types'
import { api, errorMessage } from './api'
import { CalendarView } from './components/CalendarView'
import { Composer } from './components/Composer'
import { ContactsView } from './components/ContactsView'
import { Icon } from './components/Icons'
import { MailView } from './components/MailView'
import { SettingsView } from './components/SettingsView'
import { TasksView } from './components/TasksView'
import { useToast } from './components/Toast'
import { Spinner } from './components/ui'
import { useTheme } from './theme'
import type { ComposeInit, Identity, View } from './types'
import { parseMailto } from './utils'

/** Matches PENDING_COMPOSE in the background worker. */
const PENDING_COMPOSE = 'pendingCompose'

const NAV: Array<{ view: View; label: string; icon: 'mail' | 'calendar' | 'tasks' | 'contacts' }> = [
  { view: 'mail', label: 'Mail', icon: 'mail' },
  { view: 'calendar', label: 'Calendar', icon: 'calendar' },
  { view: 'tasks', label: 'Tasks', icon: 'tasks' },
  { view: 'contacts', label: 'Contacts', icon: 'contacts' }
]

function identitiesFor(account: AccountConfig): Identity[] {
  const list: Identity[] = [
    { address: account.address, displayName: account.displayName || account.address, kind: 'self' }
  ]
  const seen = new Set([account.address.toLowerCase()])
  for (const mailbox of account.sharedMailboxes) {
    const key = mailbox.address.toLowerCase()
    if (seen.has(key)) continue
    seen.add(key)
    list.push({ address: mailbox.address, displayName: mailbox.displayName || mailbox.address, kind: 'shared' })
  }
  for (const identity of account.sendAsIdentities) {
    const key = identity.address.toLowerCase()
    if (seen.has(key)) continue
    seen.add(key)
    list.push({ address: identity.address, displayName: identity.displayName || identity.address, kind: 'sendAs' })
  }
  return list
}

export default function App() {
  const [config, setConfig] = useState<AppConfig | null>(null)
  const [loadError, setLoadError] = useState<string | null>(null)
  const [view, setView] = useState<View>('mail')
  const [mailbox, setMailbox] = useState('')
  const [compose, setCompose] = useState<{ init: ComposeInit; id: number } | null>(null)
  const [refreshToken, setRefreshToken] = useState(0)
  const { push } = useToast()
  const { theme, toggle: toggleTheme } = useTheme()

  useEffect(() => {
    api
      .getConfig()
      .then(setConfig)
      .catch((error) => setLoadError(errorMessage(error)))
  }, [])

  const account = config
    ? config.accounts.find((item) => item.id === config.activeAccountId) ?? config.accounts[0] ?? null
    : null
  const onboarded = Boolean(config?.clientId) && Boolean(account)
  const identities = useMemo(() => (account ? identitiesFor(account) : []), [account])

  useEffect(() => {
    setMailbox('')
  }, [account?.id])

  const openCompose = (init: ComposeInit) => setCompose({ init, id: Date.now() })

  // The declared protocol handler opens app.html?mailto=<link>; read it once, before the URL is tidied.
  const [mailtoFromUrl] = useState(
    () => new URLSearchParams(window.location.search).get('mailto') ?? ''
  )

  /**
   * A mailto: link arrives either as that query parameter or from the content script, which leaves it
   * in session storage and nudges this tab. Both end in a composer with the link's fields filled in.
   */
  useEffect(() => {
    if (!onboarded) return
    let alive = true
    const openLink = (raw: unknown) => {
      if (typeof raw !== 'string') return
      const fields = parseMailto(raw)
      if (fields) openCompose({ mode: 'new', ...fields })
    }
    if (mailtoFromUrl) {
      openLink(mailtoFromUrl)
      const url = new URL(window.location.href)
      url.searchParams.delete('mailto')
      window.history.replaceState(null, '', url.toString())
    }
    const consume = async () => {
      const stored = await chrome.storage.session.get(PENDING_COMPOSE)
      const raw = stored[PENDING_COMPOSE]
      if (!alive || typeof raw !== 'string') return
      await chrome.storage.session.remove(PENDING_COMPOSE)
      openLink(raw)
    }
    void consume()
    const onMessage = (message: unknown) => {
      if ((message as { type?: string } | null)?.type === 'courier:compose') void consume()
    }
    chrome.runtime.onMessage.addListener(onMessage)
    return () => {
      alive = false
      chrome.runtime.onMessage.removeListener(onMessage)
    }
  }, [onboarded, mailtoFromUrl])

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (!onboarded) return
      if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 'n') {
        event.preventDefault()
        openCompose({ mode: 'new' })
      }
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [onboarded])

  if (loadError) {
    return (
      <div className="app">
        <div className="empty-state">
          <Icon name="shield" size={32} />
          <strong>Courier could not start</strong>
          <span>{loadError}</span>
        </div>
      </div>
    )
  }

  if (!config) {
    return (
      <div className="app">
        <div className="empty-state">
          <Spinner label="Starting Courier…" />
        </div>
      </div>
    )
  }

  if (!onboarded) {
    return (
      <div className="app">
        <div className="content">
          <SettingsView config={config} activeAccount={null} welcome onConfigChange={setConfig} />
        </div>
      </div>
    )
  }

  const activeAccount = account!
  const context = { accountId: activeAccount.id, mailbox }

  const switchAccount = async (accountId: string) => {
    try {
      setConfig(await api.saveConfig({ activeAccountId: accountId }))
      setMailbox('')
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  return (
    <div className="app">
      <header className="topbar">
        <div className="brand">
          <span className="brand-mark">C</span>
          Courier
        </div>

        <nav className="tabs">
          {NAV.map((item) => (
            <button
              key={item.view}
              type="button"
              className={`tab ${view === item.view ? 'active' : ''}`}
              onClick={() => setView(item.view)}
            >
              <Icon name={item.icon} size={16} />
              {item.label}
            </button>
          ))}
        </nav>

        <div className="spacer" />

        {config.accounts.length > 1 ? (
          <select
            className="select"
            value={activeAccount.id}
            title="Account"
            onChange={(event) => switchAccount(event.target.value)}
          >
            {config.accounts.map((item) => (
              <option key={item.id} value={item.id}>
                {item.displayName || item.address}
              </option>
            ))}
          </select>
        ) : null}

        <select
          className="select"
          value={mailbox}
          title="Mailbox"
          onChange={(event) => setMailbox(event.target.value)}
        >
          <option value="">My mailbox · {activeAccount.address}</option>
          {activeAccount.sharedMailboxes.map((item) => (
            <option key={item.address} value={item.address}>
              Shared · {item.displayName}
            </option>
          ))}
        </select>

        <button type="button" className="btn primary small" onClick={() => openCompose({ mode: 'new' })}>
          <Icon name="plus" size={14} /> New
        </button>

        <button
          type="button"
          className="icon-btn"
          title={theme === 'dark' ? 'Switch to light appearance' : 'Switch to dark appearance'}
          aria-label={theme === 'dark' ? 'Switch to light appearance' : 'Switch to dark appearance'}
          onClick={toggleTheme}
        >
          <Icon name={theme === 'dark' ? 'sun' : 'moon'} size={18} />
        </button>

        <button
          type="button"
          className={`icon-btn ${view === 'settings' ? 'active' : ''}`}
          title="Settings"
          aria-label="Settings"
          onClick={() => setView('settings')}
        >
          <Icon name="settings" size={18} />
        </button>
      </header>

      <div className="workspace">
        <main className="content">
          {view === 'mail' ? (
            <MailView
              key={activeAccount.id}
              account={activeAccount}
              mailbox={mailbox}
              refreshToken={refreshToken}
              onMailboxChange={setMailbox}
              onCompose={openCompose}
              onEditDraft={(message) => openCompose({ mode: 'new', draft: message })}
              favourites={config.favourites}
              quickActions={config.quickActions}
              trustedSenders={config.trustedSenders}
              onConfigChange={setConfig}
            />
          ) : null}
          {view === 'calendar' ? <CalendarView account={activeAccount} mailbox={mailbox} /> : null}
          {view === 'tasks' ? <TasksView context={context} mailbox={mailbox} /> : null}
          {view === 'contacts' ? (
            <ContactsView account={activeAccount} mailbox={mailbox} onCompose={openCompose} />
          ) : null}
          {view === 'settings' ? (
            <SettingsView config={config} activeAccount={activeAccount} onConfigChange={setConfig} />
          ) : null}
        </main>
      </div>

      {mailbox ? (
        <div className="hint" style={{ padding: '4px 16px 6px', background: 'var(--surface)', borderTop: '1px solid var(--border)' }}>
          Working in the delegated mailbox {mailbox}
        </div>
      ) : null}

      {compose ? (
        <Composer
          key={compose.id}
          context={context}
          account={activeAccount}
          identities={identities}
          signatures={config.signatures}
          templates={config.templates}
          initial={compose.init}
          onClose={() => setCompose(null)}
          onSent={() => setRefreshToken((value) => value + 1)}
          onDraftChange={() => setRefreshToken((value) => value + 1)}
        />
      ) : null}
    </div>
  )
}
