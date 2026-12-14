import type { AccountConfig } from '@shared/types'
import { accessTokenFor } from './auth'
import { loadConfig, loadTokens, saveTokens } from './config'
import { Graph, mailboxBase, sameAddress } from './graph'

/**
 * New-mail alerts: Graph has no push channel for this extension (subscriptions need a public webhook),
 * so the worker polls the active account's Inbox once a minute — its own and every delegated mailbox —
 * draws a small dot onto the toolbar icon when mail arrived since that mailbox was last looked at, and
 * chimes for each new message.
 */

const ALARM = 'courier-new-mail'
const STATE_KEY = 'courier:newMail'
const ICON_PATH = 'icons/icon128.png'
const MARKER_COLOR = '#e5484d'

type MailboxAlert = {
  /** Newest Inbox message seen by the last check, used to detect an arrival for the chime. */
  latestReceived: string
  /** When that mailbox was last shown; the dot only covers mail newer than this. */
  seenAt: string
}

type AlertState = {
  accountId: string
  /** Keyed by mailbox: '' for the signed-in user, the SMTP address for a delegated mailbox. */
  mailboxes: Record<string, MailboxAlert>
}

/** '' plus every delegated mailbox added to the account. */
function monitoredMailboxes(account: AccountConfig): string[] {
  return ['', ...account.sharedMailboxes.map((item) => item.address)]
}

async function createGraph(account: AccountConfig): Promise<Graph | null> {
  const stored = await loadTokens(account.id)
  if (!stored) return null
  const { accessToken, tokens } = await accessTokenFor(stored)
  if (tokens !== stored) await saveTokens(tokens)
  return new Graph(() => Promise.resolve(accessToken))
}

async function newestInboxMessage(graph: Graph, mailbox: string): Promise<string> {
  const page = await graph.request<{ value?: Array<{ receivedDateTime?: string }> }>(
    `${mailboxBase(mailbox)}/mailFolders/inbox/messages?$top=1&$select=receivedDateTime&$orderby=receivedDateTime desc`
  )
  return page.value?.[0]?.receivedDateTime ?? ''
}

let cachedIcon: ImageBitmap | null = null
let markerShown: boolean | null = null

async function loadIcon(): Promise<ImageBitmap> {
  if (!cachedIcon) {
    const response = await fetch(chrome.runtime.getURL(ICON_PATH))
    cachedIcon = await createImageBitmap(await response.blob())
  }
  return cachedIcon
}

/**
 * The dot is drawn onto the icon itself: a badge would sit in a coloured pill covering the artwork,
 * which reads as a button rather than a marker.
 */
async function setMarker(show: boolean): Promise<void> {
  if (markerShown === show) return
  if (!show) {
    try {
      // The shipped sizes are crisper than scaling the one bitmap down, so use them when plain.
      await chrome.action.setIcon({
        path: {
          16: 'icons/icon16.png',
          32: 'icons/icon32.png',
          48: 'icons/icon48.png',
          128: 'icons/icon128.png'
        }
      })
      markerShown = false
    } catch {
      // Nothing to clear if the icon cannot be set.
    }
    return
  }
  try {
    const icon = await loadIcon()
    const size = icon.width
    const canvas = new OffscreenCanvas(size, size)
    const context = canvas.getContext('2d')
    if (!context) return
    context.drawImage(icon, 0, 0)
    const radius = size * 0.2
    const center = size - radius - size * 0.04
    context.beginPath()
    context.arc(center, center, radius + size * 0.02, 0, Math.PI * 2)
    context.fillStyle = '#ffffff'
    context.fill()
    context.beginPath()
    context.arc(center, center, radius, 0, Math.PI * 2)
    context.fillStyle = MARKER_COLOR
    context.fill()
    await chrome.action.setIcon({ imageData: context.getImageData(0, 0, size, size) })
    markerShown = true
  } catch {
    // If the icon cannot be drawn, fall back to a plain badge dot rather than no marker at all.
    await chrome.action.setBadgeText({ text: '·' }).catch(() => undefined)
    await chrome.action.setBadgeBackgroundColor({ color: MARKER_COLOR }).catch(() => undefined)
  }
}

let creatingOffscreen: Promise<void> | null = null

/** A service worker has no audio output, so the chime plays in a small offscreen document. */
async function ensureOffscreen(): Promise<void> {
  if (await chrome.offscreen.hasDocument()) return
  if (!creatingOffscreen) {
    creatingOffscreen = chrome.offscreen
      .createDocument({
        url: 'offscreen.html',
        reasons: [chrome.offscreen.Reason.AUDIO_PLAYBACK],
        justification: 'Play a short chime when a new message arrives'
      })
      .finally(() => {
        creatingOffscreen = null
      })
  }
  await creatingOffscreen
}

async function chime(): Promise<void> {
  try {
    await ensureOffscreen()
    await chrome.runtime.sendMessage({ type: 'courier:chime' })
  } catch {
    // A missing chime must never break polling.
  }
}

async function readState(): Promise<AlertState | undefined> {
  const stored = await chrome.storage.local.get(STATE_KEY)
  return stored[STATE_KEY] as AlertState | undefined
}

async function poll(): Promise<void> {
  const config = await loadConfig()
  const account = config.accounts.find((item) => item.id === config.activeAccountId)
  if (!account) {
    await setMarker(false)
    return
  }

  let graph: Graph | null
  try {
    graph = await createGraph(account)
  } catch {
    return
  }
  if (!graph) return

  const previous = await readState()
  const sameAccount = previous?.accountId === account.id
  // State written by an older build has no per-mailbox map; start those mailboxes from scratch.
  const known = (sameAccount && previous?.mailboxes) || {}
  const now = Date.now()

  const results = await Promise.all(
    monitoredMailboxes(account).map(async (mailbox) => {
      try {
        return { mailbox, latest: await newestInboxMessage(graph, mailbox) }
      } catch {
        // A mailbox the tenant does not grant access to must not stop the others from reporting.
        return null
      }
    })
  )

  const answered = results.filter((item): item is { mailbox: string; latest: string } => item !== null)
  // The own mailbox failing means signed out, offline or throttled: leave everything as it was.
  if (!answered.some((item) => item.mailbox === '')) return

  let unseen = false
  let arrived = false
  const mailboxes: Record<string, MailboxAlert> = { ...known }

  for (const item of answered) {
    const before = known[item.mailbox]
    const newest = item.latest ? new Date(item.latest).getTime() : 0
    // A mailbox seen for the first time starts from "now", so its existing mail is not announced.
    const seenAt = before?.seenAt ? new Date(before.seenAt).getTime() : now
    if (newest > 0 && newest > seenAt) unseen = true
    if (before && newest > new Date(before.latestReceived || 0).getTime()) arrived = true
    mailboxes[item.mailbox] = {
      latestReceived: item.latest || before?.latestReceived || '',
      seenAt: new Date(seenAt).toISOString()
    }
  }

  await setMarker(unseen)
  const state: AlertState = { accountId: account.id, mailboxes }
  await chrome.storage.local.set({ [STATE_KEY]: state })

  if (arrived) await chime()
}

/** The configured address for `mailbox`, so stored keys keep a stable spelling; '' for the own mailbox. */
function canonicalMailbox(account: AccountConfig, mailbox: string): string {
  if (!mailbox) return ''
  const match = account.sharedMailboxes.find((item) => sameAddress(item.address, mailbox))
  return match?.address ?? ''
}

/** Called when the app shows a mailbox: its Inbox has now been looked at, so its dot clears. */
export async function markMailSeen(mailbox = ''): Promise<void> {
  const config = await loadConfig()
  const account = config.accounts.find((item) => item.id === config.activeAccountId)
  if (!account) return
  const target = canonicalMailbox(account, mailbox)
  const previous = await readState()
  const known = (previous?.accountId === account.id && previous?.mailboxes) || {}
  const mailboxes: Record<string, MailboxAlert> = {
    ...known,
    [target]: { latestReceived: known[target]?.latestReceived ?? '', seenAt: new Date().toISOString() }
  }
  const state: AlertState = { accountId: account.id, mailboxes }
  await chrome.storage.local.set({ [STATE_KEY]: state })

  // Only clear the toolbar marker when nothing else is waiting; other mailboxes may still be unseen.
  const stillUnseen = Object.entries(mailboxes).some(([key, alert]) => {
    if (key === target) return false
    return alert.latestReceived ? new Date(alert.latestReceived).getTime() > new Date(alert.seenAt).getTime() : false
  })
  if (!stillUnseen) await setMarker(false)
}

export function startMailPolling(): void {
  chrome.alarms.onAlarm.addListener((alarm) => {
    if (alarm.name === ALARM) void poll()
  })
  // Older builds counted unread mail in a badge; clear any text left behind.
  void chrome.action.setBadgeText({ text: '' }).catch(() => undefined)
  void chrome.alarms.get(ALARM).then((existing) => {
    if (!existing) void chrome.alarms.create(ALARM, { periodInMinutes: 1, delayInMinutes: 1 })
  })
}

chrome.runtime.onStartup.addListener(() => {
  void poll()
})
