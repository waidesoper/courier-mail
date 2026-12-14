import { registerHandlers } from './handlers'
import { startMailPolling } from './notifications'

registerHandlers()
startMailPolling()

const APP_PAGE = 'app.html'
/** A mailto: link waiting for the app to pick it up, so a tab that is still loading still gets it. */
const PENDING_COMPOSE = 'pendingCompose'

/** Returns true when an app tab was already open, so the caller knows it is live and listening. */
async function openApp(): Promise<boolean> {
  const url = chrome.runtime.getURL(APP_PAGE)
  const existing = await chrome.tabs.query({ url })
  const tab = existing[0]
  if (tab?.id !== undefined) {
    await chrome.tabs.update(tab.id, { active: true })
    if (tab.windowId !== undefined) await chrome.windows.update(tab.windowId, { focused: true })
    return true
  }
  await chrome.tabs.create({ url })
  return false
}

/**
 * Opens a compose window for a mailto: link. A newly created tab reads the link when it mounts; a tab
 * that is already open is nudged so the composer appears there instead of a second app window.
 */
async function composeFromMailto(uri: string): Promise<void> {
  await chrome.storage.session.set({ [PENDING_COMPOSE]: uri })
  const alreadyOpen = await openApp()
  if (alreadyOpen) chrome.runtime.sendMessage({ type: 'courier:compose' }).catch(() => undefined)
}

// Sent by the content script that intercepts mailto: link clicks.
chrome.runtime.onMessage.addListener((message: unknown) => {
  const mailto = message as { type?: string; url?: string } | null
  if (mailto?.type === 'mailto:compose' && typeof mailto.url === 'string') {
    void composeFromMailto(mailto.url)
  }
})

chrome.action.onClicked.addListener(() => {
  void openApp()
})

chrome.runtime.onInstalled.addListener((details) => {
  if (details.reason === 'install') void openApp()
})
