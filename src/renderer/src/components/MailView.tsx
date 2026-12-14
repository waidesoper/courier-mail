import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type {
  AccountConfig,
  AdvancedSearch,
  AppConfig,
  FavouriteFolder,
  MailFolder,
  MailboxContext,
  MessageDetail,
  MessageListPage,
  MessageSummary,
  QuickAction
} from '@shared/types'
import { matchesShortcut } from '@shared/shortcut'
import { api, errorMessage } from '../api'
import { addressLabel, displayName, formatListDate, recipientSummary } from '../utils'
import { Icon, type IconName } from './Icons'
import { ReadingPane } from './ReadingPane'
import { useToast } from './Toast'
import type { ComposeInit } from '../types'

type Props = {
  account: AccountConfig
  mailbox: string
  refreshToken: number
  onMailboxChange: (mailbox: string) => void
  onCompose: (init: ComposeInit) => void
  /** Opens a draft from the Drafts folder in the composer. */
  onEditDraft: (message: MessageDetail) => void
  favourites: FavouriteFolder[]
  quickActions: QuickAction[]
  trustedSenders: string[]
  onConfigChange: (config: AppConfig) => void
}

/** Advanced search starts blank; applying it with nothing filled in clears the filters. */
const NO_ADVANCED_SEARCH: AdvancedSearch = {
  from: '',
  to: '',
  subject: '',
  body: '',
  receivedAfter: '',
  receivedBefore: '',
  hasAttachments: false,
  folderId: ''
}

/** How many filters are doing something, for the button's count. */
function countAdvanced(search: AdvancedSearch | null): number {
  if (!search) return 0
  return [
    search.from,
    search.to,
    search.subject,
    search.body,
    search.receivedAfter,
    search.receivedBefore,
    search.hasAttachments ? 'yes' : '',
    search.folderId
  ].filter((value) => value.trim() !== '').length
}

function folderIcon(folder: MailFolder): IconName {
  switch (folder.wellKnown) {
    case 'inbox':
      return 'inbox'
    case 'sentitems':
    case 'outbox':
      return 'send'
    case 'deleteditems':
      return 'trash'
    case 'junkemail':
      return 'junk'
    case 'drafts':
      return 'mail'
    default:
      return 'folder'
  }
}

/** '' is the signed-in user's own mailbox in a MailboxContext. */
function mailboxKey(address: string): string {
  return address || '__self__'
}

function bumpUnread(
  trees: Record<string, MailFolder[]>,
  mailboxAddress: string,
  id: string,
  delta: number
): Record<string, MailFolder[]> {
  const folders = trees[mailboxAddress]
  if (!folders) return trees
  return {
    ...trees,
    [mailboxAddress]: folders.map((folder) =>
      folder.id === id
        ? { ...folder, unreadItemCount: Math.max(0, folder.unreadItemCount + delta) }
        : folder
    )
  }
}

/**
 * Which mailbox groups are folded away, remembered per account so the tree looks the same next time
 * the app opens.
 */
function collapsedStorageKey(accountId: string): string {
  return `courier:collapsed:${accountId}`
}

function readCollapsed(accountId: string): string[] {
  try {
    const raw = localStorage.getItem(collapsedStorageKey(accountId))
    const parsed = raw ? (JSON.parse(raw) as unknown) : []
    return Array.isArray(parsed) ? parsed.filter((item): item is string => typeof item === 'string') : []
  } catch {
    return []
  }
}

function writeCollapsed(accountId: string, keys: string[]): void {
  try {
    localStorage.setItem(collapsedStorageKey(accountId), JSON.stringify(keys))
  } catch {
    // Losing this preference is harmless.
  }
}

/** The folder last opened in this account, so reopening the app lands where the user left off. */
function folderStorageKey(accountId: string): string {
  return `courier:folder:${accountId}`
}

function readFolderPreference(
  account: AccountConfig,
  fallbackMailbox: string
): { mailbox: string; folderId: string } {
  try {
    const raw = localStorage.getItem(folderStorageKey(account.id))
    if (raw) {
      const parsed = JSON.parse(raw) as { mailbox?: unknown; folderId?: unknown }
      const mailbox = typeof parsed.mailbox === 'string' ? parsed.mailbox : ''
      const folderId = typeof parsed.folderId === 'string' ? parsed.folderId : ''
      const mailboxStillKnown =
        mailbox === '' ||
        account.sharedMailboxes.some((item) => item.address.toLowerCase() === mailbox.toLowerCase())
      if (folderId && mailboxStillKnown) return { mailbox, folderId }
    }
  } catch {
    // A corrupt preference just means starting in the Inbox.
  }
  return { mailbox: fallbackMailbox, folderId: 'inbox' }
}

/** The message that was open in this account, restored only when it belonged to the remembered folder. */
function messageStorageKey(accountId: string): string {
  return `courier:message:${accountId}`
}

function readMessagePreference(
  account: AccountConfig,
  selection: { mailbox: string; folderId: string }
): string | null {
  try {
    const raw = localStorage.getItem(messageStorageKey(account.id))
    if (!raw) return null
    const parsed = JSON.parse(raw) as { mailbox?: unknown; folderId?: unknown; messageId?: unknown }
    if (
      typeof parsed.messageId === 'string' &&
      parsed.messageId &&
      parsed.mailbox === selection.mailbox &&
      parsed.folderId === selection.folderId
    ) {
      return parsed.messageId
    }
  } catch {
    // Ignore a corrupt preference.
  }
  return null
}

export function MailView({
  account,
  mailbox,
  refreshToken,
  onMailboxChange,
  onCompose,
  onEditDraft,
  favourites,
  quickActions,
  onConfigChange,
  trustedSenders
}: Props) {
  const { push } = useToast()
  const [selection, setSelection] = useState<{ mailbox: string; folderId: string }>(() =>
    readFolderPreference(account, mailbox)
  )
  const [trees, setTrees] = useState<Record<string, MailFolder[]>>({})
  const [treeErrors, setTreeErrors] = useState<Record<string, string>>({})
  const [foldersLoading, setFoldersLoading] = useState(true)
  const [collapsed, setCollapsed] = useState<string[]>(() => readCollapsed(account.id))
  const [page, setPage] = useState<MessageListPage>({ items: [], nextLink: null })
  const [loading, setLoading] = useState(true)
  const [loadingMore, setLoadingMore] = useState(false)
  const [selectedId, setSelectedId] = useState<string | null>(() =>
    readMessagePreference(account, selection)
  )
  // Messages ticked for a bulk action. Cleared whenever the list shows something else.
  const [checkedIds, setCheckedIds] = useState<string[]>([])
  const [bulkBusy, setBulkBusy] = useState(false)
  // The id restored from the last session: if it fails to load, it is dropped quietly rather than
  // showing an error before the user has touched anything.
  const restoringMessage = useRef<string | null>(selectedId)
  const [message, setMessage] = useState<MessageDetail | null>(null)
  const [messageLoading, setMessageLoading] = useState(false)
  const [searchInput, setSearchInput] = useState('')
  const [query, setQuery] = useState('')
  const [advancedOpen, setAdvancedOpen] = useState(false)
  const [advancedForm, setAdvancedForm] = useState<AdvancedSearch>(NO_ADVANCED_SEARCH)
  // The filters actually applied to the list; the form can hold edits that were not applied yet.
  const [advanced, setAdvanced] = useState<AdvancedSearch | null>(null)
  // Any keyword or advanced filter means the list is showing search results, not a folder.
  const searching = Boolean(query.trim() || advanced)
  const filterCount = countAdvanced(advanced)
  const [tick, setTick] = useState(0)
  const [folderTick, setFolderTick] = useState(0)
  const forceFolders = useRef(false)
  const listTop = useRef<HTMLDivElement>(null)
  const [dragOverFolder, setDragOverFolder] = useState<string | null>(null)
  const [draggingId, setDraggingId] = useState<string | null>(null)
  const [dragFavourite, setDragFavourite] = useState<string | null>(null)
  const [dragOverFavourite, setDragOverFavourite] = useState<string | null>(null)
  // Conversations whose thread this session has loaded, with the dates of your latest reply and
  // your latest forward in each. Exchange flags neither, so both are read from the thread.
  const [threadFlags, setThreadFlags] = useState<
    Record<string, { repliedAt: string; forwardedAt: string }>
  >({})

  const context = useMemo<MailboxContext>(
    () => ({ accountId: account.id, mailbox: selection.mailbox }),
    [account.id, selection.mailbox]
  )

  /** The mailbox being read: the shared mailbox when one is selected, otherwise the account. */
  const selfAddress = (selection.mailbox || account.address).trim().toLowerCase()

  const noteThread = useCallback(
    (info: { conversationId: string; repliedAt: string | null; forwardedAt: string | null }) => {
      const next = { repliedAt: info.repliedAt ?? '', forwardedAt: info.forwardedAt ?? '' }
      setThreadFlags((current) => {
        const previous = current[info.conversationId]
        if (
          previous &&
          previous.repliedAt === next.repliedAt &&
          previous.forwardedAt === next.forwardedAt
        ) {
          return current
        }
        if (!next.repliedAt && !next.forwardedAt) {
          if (!previous) return current
          const copy = { ...current }
          delete copy[info.conversationId]
          return copy
        }
        return { ...current, [info.conversationId]: next }
      })
    },
    []
  )

  const groups = useMemo(
    () => [
      {
        address: '',
        key: mailboxKey(''),
        label: account.displayName || account.address,
        title: account.address,
        self: true
      },
      ...account.sharedMailboxes.map((item) => ({
        address: item.address,
        key: mailboxKey(item.address),
        label: item.displayName || item.address,
        title: item.address,
        self: false
      }))
    ],
    [account.displayName, account.address, account.sharedMailboxes]
  )
  const mailboxKeyString = groups.map((group) => group.key).join('|')

  // Restoring a folder inside a delegated mailbox also has to tell the app which mailbox is active.
  useEffect(() => {
    if (selection.mailbox !== mailbox) onMailboxChange(selection.mailbox)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  useEffect(() => {
    try {
      localStorage.setItem(folderStorageKey(account.id), JSON.stringify(selection))
    } catch {
      // Losing this preference is harmless.
    }
  }, [account.id, selection])

  // A mailbox picked elsewhere (for example the topbar selector) resets the tree to its Inbox. The
  // first run is skipped so a remembered folder is not overwritten by the initial mailbox value.
  const lastMailbox = useRef(mailbox)
  useEffect(() => {
    if (lastMailbox.current === mailbox) return
    lastMailbox.current = mailbox
    setSelection((current) => (current.mailbox === mailbox ? current : { mailbox, folderId: 'inbox' }))
    // Folder ids belong to one mailbox, so a folder filter cannot follow the switch.
    setAdvanced(null)
    setAdvancedForm(NO_ADVANCED_SEARCH)
  }, [mailbox])

  useEffect(() => {
    let alive = true
    const force = forceFolders.current
    forceFolders.current = false
    setFoldersLoading(true)
    Promise.all(
      groups.map(async (group) => {
        try {
          const folders = await api.listFolders({ accountId: account.id, mailbox: group.address }, force)
          return { address: group.address, folders, error: null as string | null }
        } catch (error) {
          return { address: group.address, folders: [] as MailFolder[], error: errorMessage(error) }
        }
      })
    )
      .then((results) => {
        if (!alive) return
        const nextTrees: Record<string, MailFolder[]> = {}
        const nextErrors: Record<string, string> = {}
        for (const result of results) {
          nextTrees[result.address] = result.folders
          if (result.error) nextErrors[result.address] = result.error
        }
        setTrees(nextTrees)
        setTreeErrors(nextErrors)
        setFoldersLoading(false)
      })
      .catch((error) => {
        if (!alive) return
        setFoldersLoading(false)
        push(errorMessage(error), 'error')
      })
    return () => {
      alive = false
    }
  }, [account.id, mailboxKeyString, folderTick, refreshToken])

  useEffect(() => {
    let alive = true
    setLoading(true)
    api
      .listMessages(context, {
        // A folder filter keeps the search inside that folder; otherwise a search spans the whole
        // mailbox, and the folder only matters when browsing.
        folderId: advanced?.folderId || (searching ? undefined : selection.folderId),
        search: query || undefined,
        advanced: advanced ?? undefined
      })
      .then((result) => {
        if (!alive) return
        setPage(result)
        // A refetch can drop ticked messages; keep the bulk bar's count honest.
        setCheckedIds((current) => {
          if (!current.length) return current
          const present = new Set(result.items.map((item) => item.id))
          const next = current.filter((id) => present.has(id))
          return next.length === current.length ? current : next
        })
        // Looking at this mailbox's list is what clears its new-mail dot.
        void api.markSeen(selection.mailbox).catch(() => undefined)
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
  }, [context, selection.folderId, query, advanced, tick, refreshToken])

  // A different folder, mailbox or search starts a new selection.
  useEffect(() => {
    setCheckedIds([])
  }, [context, selection.folderId, query, advanced])

  useEffect(() => {
    try {
      if (selectedId) {
        localStorage.setItem(
          messageStorageKey(account.id),
          JSON.stringify({ mailbox: selection.mailbox, folderId: selection.folderId, messageId: selectedId })
        )
      } else {
        localStorage.removeItem(messageStorageKey(account.id))
      }
    } catch {
      // Losing this preference is harmless.
    }
  }, [account.id, selection.mailbox, selection.folderId, selectedId])

  // Opening the app, or coming back to it, counts as looking at the mailbox on screen.
  useEffect(() => {
    const markSeen = () => {
      void api.markSeen(selection.mailbox).catch(() => undefined)
    }
    if (document.visibilityState === 'visible') markSeen()
    const onVisibility = () => {
      if (document.visibilityState === 'visible') markSeen()
    }
    window.addEventListener('focus', markSeen)
    document.addEventListener('visibilitychange', onVisibility)
    return () => {
      window.removeEventListener('focus', markSeen)
      document.removeEventListener('visibilitychange', onVisibility)
    }
  }, [selection.mailbox])

  useEffect(() => {
    if (!selectedId) {
      setMessage(null)
      return
    }
    let alive = true
    setMessageLoading(true)
    setMessage((current) => (current?.id === selectedId ? current : null))
    api
      .getMessage(context, selectedId)
      .then((result) => {
        if (!alive) return
        restoringMessage.current = null
        setMessage(result)
        if (!result.isRead) {
          setPage((current) => ({
            ...current,
            items: current.items.map((item) => (item.id === result.id ? { ...item, isRead: true } : item))
          }))
          setTrees((current) => bumpUnread(current, selection.mailbox, selection.folderId, -1))
          api.markRead(context, result.id, true).catch(() => undefined)
        }
      })
      .catch((error) => {
        if (!alive) return
        if (restoringMessage.current === selectedId) {
          // The remembered message is gone (deleted or moved): open with nothing selected.
          restoringMessage.current = null
          setSelectedId(null)
          return
        }
        push(errorMessage(error), 'error')
      })
      .finally(() => {
        if (alive) setMessageLoading(false)
      })
    return () => {
      alive = false
    }
  }, [selectedId, context, selection.folderId, selection.mailbox])

  useEffect(() => {
    const timer = window.setInterval(() => {
      if (document.visibilityState === 'visible') setTick((value) => value + 1)
    }, 90_000)
    return () => window.clearInterval(timer)
  }, [])

  const loadMore = async () => {
    if (!page.nextLink) return
    setLoadingMore(true)
    try {
      const next = await api.listMessages(context, {
        nextLink: page.nextLink,
        search: query || undefined,
        advanced: advanced ?? undefined
      })
      setPage((current) => ({ items: [...current.items, ...next.items], nextLink: next.nextLink }))
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setLoadingMore(false)
    }
  }

  const refresh = () => {
    setTick((value) => value + 1)
    forceFolders.current = true
    setFolderTick((value) => value + 1)
  }

  /** Drafts are unfinished messages: opening one means carrying on writing it. */
  const openDraft = async (item: MessageSummary) => {
    try {
      onEditDraft(await api.getMessage(context, item.id))
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const selectFolder = (mailboxAddress: string, id: string) => {
    setQuery('')
    setSearchInput('')
    setAdvanced(null)
    setAdvancedForm(NO_ADVANCED_SEARCH)
    setSelectedId(null)
    setSelection({ mailbox: mailboxAddress, folderId: id })
    if (mailboxAddress !== mailbox) onMailboxChange(mailboxAddress)
  }

  /** Applies the form: filled fields become filters, an empty form clears them. */
  const applyFilters = () => {
    setAdvanced(countAdvanced(advancedForm) ? { ...advancedForm } : null)
    setQuery(searchInput.trim())
    setSelectedId(null)
    setAdvancedOpen(false)
  }

  const resetFilters = () => {
    setAdvancedForm(NO_ADVANCED_SEARCH)
    setAdvanced(null)
    setSelectedId(null)
  }

  const clearSearch = () => {
    setSearchInput('')
    setQuery('')
    resetFilters()
  }

  const favouriteKey = (mailboxAddress: string, folderId: string) =>
    `${account.id}|${mailboxAddress}|${folderId}`

  const isFavourite = (mailboxAddress: string, folderId: string) =>
    favourites.some((item) => item.key === favouriteKey(mailboxAddress, folderId))

  const labelForMailbox = (address: string) => {
    const group = groups.find((item) => item.address === address)
    return group?.label || address || account.address
  }

  const wellKnownIcon = (wellKnown: string | null): IconName => {
    switch (wellKnown) {
      case 'inbox':
        return 'inbox'
      case 'sentitems':
      case 'outbox':
        return 'send'
      case 'deleteditems':
        return 'trash'
      case 'junkemail':
        return 'junk'
      case 'drafts':
        return 'mail'
      default:
        return 'folder'
    }
  }

  /** "Always trust this sender" from the reading pane: images from them load from now on. */
  const trustSender = async (address: string) => {
    const entry = address.trim().toLowerCase()
    if (!entry || trustedSenders.includes(entry)) return
    try {
      onConfigChange(await api.saveConfig({ trustedSenders: [...trustedSenders, entry] }))
      push(`${entry} is now trusted: its images load automatically.`)
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const runQuickAction = async (actionId: string) => {
    if (!message) return
    const action = quickActions.find((item) => item.id === actionId)
    try {
      const result = await api.runQuickAction(context, message.id, actionId)
      if (result.moved) {
        setSelectedId(null)
        setMessage(null)
        setPage((current) => ({ ...current, items: current.items.filter((item) => item.id !== message.id) }))
        refresh()
      } else {
        setTick((value) => value + 1)
      }
      push(
        `${action?.name ?? 'Quick action'} done${result.moved ? ' and filed' : ''}${
          result.called ? ' and sent to its endpoint' : ''
        }`
      )
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const moveFavourite = async (fromKey: string, toKey: string) => {
    if (fromKey === toKey) return
    const keys = favourites.map((item) => item.key)
    const from = keys.indexOf(fromKey)
    const to = keys.indexOf(toKey)
    if (from < 0 || to < 0) return
    const next = [...keys]
    const [moved] = next.splice(from, 1)
    if (!moved) return
    next.splice(to, 0, moved)
    try {
      onConfigChange(await api.reorderFavourites(next))
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const toggleFavourite = async (mailboxAddress: string, folder: MailFolder) => {
    const starred = isFavourite(mailboxAddress, folder.id)
    try {
      const updated = starred
        ? await api.removeFavourite(favouriteKey(mailboxAddress, folder.id))
        : await api.addFavourite({
            key: favouriteKey(mailboxAddress, folder.id),
            accountId: account.id,
            mailbox: mailboxAddress,
            folderId: folder.id,
            displayName: folder.displayName,
            wellKnown: folder.wellKnown
          })
      onConfigChange(updated)
      push(starred ? `${folder.displayName} removed from favourites` : `${folder.displayName} added to favourites`)
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const dropFavourite = async (favourite: FavouriteFolder) => {
    try {
      onConfigChange(await api.removeFavourite(favourite.key))
      push(`${favourite.displayName} removed from favourites`)
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  /**
   * The default drag image is a snapshot of the whole row, which hides the folder tree underneath.
   * A small translucent chip with just the subject keeps both the target folder and the message
   * being moved visible.
   */
  const startDrag = (event: React.DragEvent<HTMLElement>, item: MessageSummary) => {
    event.dataTransfer.setData('text/plain', `courier-message:${item.id}`)
    event.dataTransfer.effectAllowed = 'move'
    setDraggingId(item.id)
    const ghost = document.createElement('div')
    ghost.className = 'drag-ghost'
    ghost.textContent = item.subject || '(no subject)'
    document.body.appendChild(ghost)
    event.dataTransfer.setDragImage(ghost, 12, 12)
    window.setTimeout(() => ghost.remove(), 500)
  }

  const moveMessageTo = async (messageId: string, folder: MailFolder) => {
    if (folder.id === selection.folderId) return
    try {
      await api.moveMessage(context, messageId, folder.id)
      setSelectedId((current) => (current === messageId ? null : current))
      setPage((current) => ({ ...current, items: current.items.filter((item) => item.id !== messageId) }))
      refresh()
      push(`Moved to ${folder.displayName}`)
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const reportMessage = async (kind: 'junk' | 'phishing') => {
    if (!message) return
    const folders = trees[selection.mailbox] ?? []
    const junk = folders.find((folder) => folder.wellKnown === 'junkemail')
    if (!junk) {
      push('This mailbox has no Junk Email folder to move the message into.', 'error')
      return
    }
    try {
      await api.moveMessage(context, message.id, junk.id)
      setSelectedId(null)
      setMessage(null)
      setPage((current) => ({ ...current, items: current.items.filter((item) => item.id !== message.id) }))
      refresh()
      push(
        kind === 'junk'
          ? 'Reported as junk and moved to Junk Email'
          : 'Reported as phishing and moved to Junk Email'
      )
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const toggleGroup = (key: string) => {
    const next = collapsed.includes(key)
      ? collapsed.filter((item) => item !== key)
      : [...collapsed, key]
    setCollapsed(next)
    writeCollapsed(account.id, next)
  }

  const toggleChecked = (id: string) => {
    setCheckedIds((current) =>
      current.includes(id) ? current.filter((item) => item !== id) : [...current, id]
    )
  }

  /** Applies one Graph change per ticked message, keeping the ones that succeeded. */
  const runBulk = async (done: string, action: (id: string) => Promise<void>) => {
    const ids = checkedIds
    if (!ids.length || bulkBusy) return
    setBulkBusy(true)
    const succeeded: string[] = []
    let failure: unknown = null
    for (const id of ids) {
      try {
        await action(id)
        succeeded.push(id)
      } catch (error) {
        failure = error
      }
    }
    setBulkBusy(false)
    if (succeeded.length) {
      const gone = new Set(succeeded)
      setCheckedIds((current) => current.filter((id) => !gone.has(id)))
      if (selectedId && gone.has(selectedId)) {
        setSelectedId(null)
        setMessage(null)
      }
      setPage((current) => ({
        ...current,
        items: current.items.filter((item) => !gone.has(item.id))
      }))
      refresh()
    }
    if (!failure) {
      push(`${succeeded.length} message${succeeded.length === 1 ? '' : 's'} ${done}`)
    } else if (succeeded.length) {
      push(`${succeeded.length} ${done}, ${ids.length - succeeded.length} failed`, 'error')
    } else {
      push(errorMessage(failure), 'error')
    }
  }

  const archiveChecked = () => {
    const archive = (trees[selection.mailbox] ?? []).find((folder) => folder.wellKnown === 'archive')
    if (!archive) {
      push('This mailbox has no Archive folder.', 'error')
      return
    }
    void runBulk('archived', (id) => api.moveMessage(context, id, archive.id))
  }

  const deleteChecked = () => {
    void runBulk('moved to Deleted Items', (id) => api.deleteMessage(context, id))
  }

  const archiveSelected = async () => {
    if (!message) return
    const folders = trees[selection.mailbox] ?? []
    const archive = folders.find((folder) => folder.wellKnown === 'archive')
    if (!archive) {
      push('This mailbox has no Archive folder.', 'error')
      return
    }
    try {
      await api.moveMessage(context, message.id, archive.id)
      setSelectedId(null)
      setMessage(null)
      setPage((current) => ({ ...current, items: current.items.filter((item) => item.id !== message.id) }))
      refresh()
      push('Archived')
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const deleteSelected = async () => {
    if (!message) return
    try {
      await api.deleteMessage(context, message.id)
      setSelectedId(null)
      setMessage(null)
      setPage((current) => ({ ...current, items: current.items.filter((item) => item.id !== message.id) }))
      refresh()
      push('Message moved to Deleted Items')
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const toggleFlag = async () => {
    if (!message) return
    const flagged = !message.flagged
    try {
      await api.setFlag(context, message.id, flagged)
      setMessage({ ...message, flagged })
      setPage((current) => ({
        ...current,
        items: current.items.map((item) => (item.id === message.id ? { ...item, flagged } : item))
      }))
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const markUnread = async () => {
    if (!message) return
    try {
      await api.markRead(context, message.id, false)
      setMessage({ ...message, isRead: false })
      setPage((current) => ({
        ...current,
        items: current.items.map((item) => (item.id === message.id ? { ...item, isRead: false } : item))
      }))
      setTrees((current) => bumpUnread(current, selection.mailbox, selection.folderId, 1))
      push('Marked as unread')
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  const markRead = async () => {
    if (!message) return
    try {
      await api.markRead(context, message.id, true)
      setMessage({ ...message, isRead: true })
      setPage((current) => ({
        ...current,
        items: current.items.map((item) => (item.id === message.id ? { ...item, isRead: true } : item))
      }))
      setTrees((current) => bumpUnread(current, selection.mailbox, selection.folderId, -1))
      push('Marked as read')
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  /** Moves the open message up or down the list, opening whichever it lands on. */
  const stepSelection = (delta: number) => {
    if (!page.items.length) return
    const index = selectedId ? page.items.findIndex((item) => item.id === selectedId) : -1
    const nextIndex =
      index < 0 ? (delta > 0 ? 0 : page.items.length - 1) : index + delta
    const next = page.items[Math.min(page.items.length - 1, Math.max(0, nextIndex))]
    if (next) setSelectedId(next.id)
  }

  /**
   * Outlook-style single-key shortcuts for the list. They stay quiet while typing, while a dialog or
   * the composer is open, and whenever a modifier is held, so they never shadow a browser shortcut.
   */
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.defaultPrevented || event.ctrlKey || event.metaKey || event.altKey) return
      const target = event.target as HTMLElement | null
      if (target) {
        const tag = target.tagName
        if (target.isContentEditable || tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return
      }
      // The composer and dialogs take the keyboard while they are open.
      if (document.querySelector('.composer')) return

      // A quick action listens on its own single key; the list keeps its letters to itself, so one
      // never shadows reply, forward or a move down the list.
      const action = message ? quickActions.find((item) => matchesShortcut(event, item.shortcut)) : undefined
      if (action) {
        event.preventDefault()
        void runQuickAction(action.id)
        return
      }

      const hasChecked = checkedIds.length > 0
      switch (event.key) {
        case 'Delete':
        case 'Backspace':
          if (!hasChecked && !message) return
          event.preventDefault()
          if (hasChecked) deleteChecked()
          else void deleteSelected()
          return
        case 'e':
        case 'E':
          if (!hasChecked && !message) return
          event.preventDefault()
          if (hasChecked) archiveChecked()
          else void archiveSelected()
          return
        case 'r':
          if (!message) return
          event.preventDefault()
          onCompose({ mode: 'reply', message })
          return
        case 'R':
          if (!message) return
          event.preventDefault()
          onCompose({ mode: 'replyAll', message })
          return
        case 'f':
        case 'F':
          if (!message) return
          event.preventDefault()
          onCompose({ mode: 'forward', message })
          return
        case 'u':
        case 'U':
          if (!message) return
          event.preventDefault()
          if (message.isRead) void markUnread()
          else void markRead()
          return
        case 'ArrowDown':
        case 'j':
          if (!page.items.length) return
          event.preventDefault()
          stepSelection(1)
          return
        case 'ArrowUp':
        case 'k':
          if (!page.items.length) return
          event.preventDefault()
          stepSelection(-1)
          return
      }
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [checkedIds, page.items, selectedId, message, onCompose, quickActions])

  // A selection moved by keyboard has to be brought into view, not just opened.
  useEffect(() => {
    if (!selectedId) return
    const node = listTop.current?.querySelector(`[data-msg-id="${CSS.escape(selectedId)}"]`)
    node?.scrollIntoView({ block: 'nearest' })
  }, [selectedId])

  const activeMailboxLabel =
    groups.find((group) => group.address === selection.mailbox)?.title || selection.mailbox
  /** Folders the advanced search can be kept to: the open mailbox's own tree. */
  const folderOptions = trees[selection.mailbox] ?? []
  const activeWellKnown =
    (trees[selection.mailbox] ?? []).find((folder) => folder.id === selection.folderId)?.wellKnown ?? null
  // Sent mail is always from you, so those rows are about who it went to instead.
  const sentView = !searching && (activeWellKnown === 'sentitems' || activeWellKnown === 'outbox')
  const draftView = !searching && activeWellKnown === 'drafts'
  // Everything a bulk move can target, minus the folder being read.
  const moveTargets = (trees[selection.mailbox] ?? []).filter(
    (folder) => folder.id !== selection.folderId
  )

  return (
    <div className="mail">
      <aside className="folder-pane">
        <div className="pane-head">
          <span className="pane-title">Mail</span>
          <button type="button" className="icon-btn" onClick={refresh} title="Refresh" aria-label="Refresh">
            <Icon name="refresh" size={15} />
          </button>
        </div>
        <div className="folder-list">
          {favourites.length ? (
            <div className="favourites">
              <div className="favourites-head">
                <span>Favourites</span>
                <span className="hint">drag to reorder</span>
              </div>
              {favourites.map((favourite) => {
                const source = trees[favourite.mailbox] ?? []
                const unread = source.find((folder) => folder.id === favourite.folderId)?.unreadItemCount ?? 0
                return (
                  <div
                    className={`folder-row favourite-row ${
                      dragFavourite === favourite.key ? 'dragging' : ''
                    } ${dragOverFavourite === favourite.key ? 'drop-target' : ''}`}
                    key={favourite.key}
                    draggable
                    onDragStart={(event) => {
                      event.dataTransfer.setData('text/plain', `courier-favourite:${favourite.key}`)
                      event.dataTransfer.effectAllowed = 'move'
                      setDragFavourite(favourite.key)
                    }}
                    onDragEnd={() => {
                      setDragFavourite(null)
                      setDragOverFavourite(null)
                    }}
                    onDragOver={(event) => {
                      if (!dragFavourite || dragFavourite === favourite.key) return
                      event.preventDefault()
                      event.dataTransfer.dropEffect = 'move'
                      setDragOverFavourite(favourite.key)
                    }}
                    onDragLeave={() => setDragOverFavourite(null)}
                    onDrop={(event) => {
                      const raw = event.dataTransfer.getData('text/plain')
                      if (!raw.startsWith('courier-favourite:')) return
                      event.preventDefault()
                      setDragOverFavourite(null)
                      void moveFavourite(raw.slice('courier-favourite:'.length), favourite.key)
                    }}
                  >
                    <button
                      type="button"
                      className={`folder favourite ${
                        selection.mailbox === favourite.mailbox && selection.folderId === favourite.folderId
                          ? 'active'
                          : ''
                      }`}
                      onClick={() => selectFolder(favourite.mailbox, favourite.folderId)}
                      title={`${favourite.displayName} · ${labelForMailbox(favourite.mailbox)}${
                        unread ? ` · ${unread} unread` : ''
                      }`}
                    >
                      <Icon name={wellKnownIcon(favourite.wellKnown)} size={15} />
                      <span className="favourite-text">
                        <span className="folder-name">{favourite.displayName}</span>
                        {favourite.mailbox ? (
                          <span className="favourite-source">{labelForMailbox(favourite.mailbox)}</span>
                        ) : null}
                      </span>
                      {unread > 0 ? <span className="badge">{unread}</span> : null}
                    </button>
                    <button
                      type="button"
                      className="fav-star on"
                      title="Remove from favourites"
                      aria-label={`Remove ${favourite.displayName} from favourites`}
                      onClick={() => void dropFavourite(favourite)}
                    >
                      ★
                    </button>
                  </div>
                )
              })}
            </div>
          ) : null}
          {groups.map((group) => {
            const groupFolders = trees[group.address] ?? []
            const expanded = !collapsed.includes(group.key)
            const inbox = groupFolders.find((folder) => folder.wellKnown === 'inbox')
            const error = treeErrors[group.address]
            return (
              <div className="mailbox-group" key={group.key}>
                <button
                  type="button"
                  className="mailbox-root"
                  aria-expanded={expanded}
                  title={group.title}
                  onClick={() => toggleGroup(group.key)}
                >
                  <Icon name="chevronDown" size={12} className="chevron" />
                  <Icon name={group.self ? 'mail' : 'people'} size={14} />
                  <span className="mailbox-root-name">{group.label}</span>
                  {!expanded && inbox && inbox.unreadItemCount > 0 ? (
                    <span className="badge">{inbox.unreadItemCount}</span>
                  ) : null}
                </button>
                {expanded ? (
                  <>
                    {groupFolders.map((folder) => {
                      const starred = isFavourite(group.address, folder.id)
                      const dropAllowed = group.address === selection.mailbox
                      const dropKey = `${group.address}|${folder.id}`
                      return (
                        <div
                          className={`folder-row ${dragOverFolder === dropKey ? 'drop-target' : ''}`}
                          key={folder.id}
                        >
                          <button
                            type="button"
                            className={`folder ${
                              selection.mailbox === group.address && selection.folderId === folder.id && !searching
                                ? 'active'
                                : ''
                            }`}
                            style={{ paddingLeft: 20 + folder.depth * 14 }}
                            onClick={() => selectFolder(group.address, folder.id)}
                            title={folder.displayName}
                            onDragOver={(event) => {
                              if (!dropAllowed) return
                              if (!event.dataTransfer.types.includes('text/plain')) return
                              event.preventDefault()
                              event.dataTransfer.dropEffect = 'move'
                              setDragOverFolder(dropKey)
                            }}
                            onDragLeave={() => setDragOverFolder(null)}
                            onDrop={(event) => {
                              if (!dropAllowed) return
                              const raw = event.dataTransfer.getData('text/plain')
                              if (!raw.startsWith('courier-message:')) return
                              event.preventDefault()
                              setDragOverFolder(null)
                              void moveMessageTo(raw.slice('courier-message:'.length), folder)
                            }}
                          >
                            <Icon name={folderIcon(folder)} size={16} />
                            <span className="folder-name">{folder.displayName}</span>
                            {folder.unreadItemCount > 0 ? (
                              <span className="badge">{folder.unreadItemCount}</span>
                            ) : null}
                          </button>
                          <button
                            type="button"
                            className={`fav-star ${starred ? 'on' : ''}`}
                            title={starred ? 'Remove from favourites' : 'Add to favourites'}
                            aria-label={starred ? 'Remove from favourites' : 'Add to favourites'}
                            onClick={() => void toggleFavourite(group.address, folder)}
                          >
                            ★
                          </button>
                        </div>
                      )
                    })}
                    {!groupFolders.length ? (
                      <div className="folder-hint">
                        {error ? error : foldersLoading ? 'Loading folders…' : 'No folders'}
                      </div>
                    ) : null}
                  </>
                ) : null}
              </div>
            )
          })}
        </div>
      </aside>

      <section className="list-pane">
        <div className="list-head">
          <div className="search-stack">
            <form
              className="search-row"
              onSubmit={(event) => {
                event.preventDefault()
                setQuery(searchInput.trim())
                setSelectedId(null)
              }}
            >
              <input
                className="input"
                placeholder={`Search ${activeMailboxLabel}`}
                value={searchInput}
                onChange={(event) => setSearchInput(event.target.value)}
              />
              <button
                type="button"
                className={`btn small ${advancedOpen ? 'primary' : 'ghost'}`}
                title="Advanced search"
                aria-expanded={advancedOpen}
                onClick={() => setAdvancedOpen((open) => !open)}
              >
                Filters{filterCount ? ` · ${filterCount}` : ''}
              </button>
              {searching ? (
                <button
                  type="button"
                  className="icon-btn"
                  title="Clear search and filters"
                  aria-label="Clear search and filters"
                  onClick={clearSearch}
                >
                  <Icon name="close" size={15} />
                </button>
              ) : null}
            </form>

            {advancedOpen ? (
              <div className="adv-search">
                <div className="adv-grid">
                  <label className="adv-field wide">
                    <span>Folder</span>
                    <select
                      className="input"
                      value={advancedForm.folderId}
                      onChange={(event) =>
                        setAdvancedForm((current) => ({ ...current, folderId: event.target.value }))
                      }
                      disabled={!folderOptions.length}
                    >
                      <option value="">Any folder</option>
                      {folderOptions.map((folder) => (
                        <option key={folder.id} value={folder.id}>
                          {'— '.repeat(folder.depth)}
                          {folder.displayName}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="adv-field">
                    <span>From</span>
                    <input
                      className="input"
                      value={advancedForm.from}
                      placeholder="name or address"
                      onChange={(event) =>
                        setAdvancedForm((current) => ({ ...current, from: event.target.value }))
                      }
                    />
                  </label>
                  <label className="adv-field">
                    <span>To</span>
                    <input
                      className="input"
                      value={advancedForm.to}
                      placeholder="name or address"
                      onChange={(event) =>
                        setAdvancedForm((current) => ({ ...current, to: event.target.value }))
                      }
                    />
                  </label>
                  <label className="adv-field">
                    <span>Subject</span>
                    <input
                      className="input"
                      value={advancedForm.subject}
                      placeholder="words in the subject"
                      onChange={(event) =>
                        setAdvancedForm((current) => ({ ...current, subject: event.target.value }))
                      }
                    />
                  </label>
                  <label className="adv-field">
                    <span>Body</span>
                    <input
                      className="input"
                      value={advancedForm.body}
                      placeholder="words in the message"
                      onChange={(event) =>
                        setAdvancedForm((current) => ({ ...current, body: event.target.value }))
                      }
                    />
                  </label>
                  <label className="adv-field">
                    <span>Received after</span>
                    <input
                      className="input"
                      type="date"
                      value={advancedForm.receivedAfter}
                      onChange={(event) =>
                        setAdvancedForm((current) => ({ ...current, receivedAfter: event.target.value }))
                      }
                    />
                  </label>
                  <label className="adv-field">
                    <span>Received before</span>
                    <input
                      className="input"
                      type="date"
                      value={advancedForm.receivedBefore}
                      onChange={(event) =>
                        setAdvancedForm((current) => ({ ...current, receivedBefore: event.target.value }))
                      }
                    />
                  </label>
                </div>
                <div className="adv-actions">
                  <label className="adv-check">
                    <input
                      type="checkbox"
                      checked={advancedForm.hasAttachments}
                      onChange={(event) =>
                        setAdvancedForm((current) => ({ ...current, hasAttachments: event.target.checked }))
                      }
                    />
                    <span>Has attachments</span>
                  </label>
                  <div className="spacer" />
                  <button type="button" className="btn small ghost" onClick={resetFilters}>
                    Reset
                  </button>
                  <button type="button" className="btn small primary" onClick={applyFilters}>
                    Apply
                  </button>
                </div>
              </div>
            ) : null}
          </div>
        </div>

        {checkedIds.length ? (
          <div className="bulk-bar">
            <span className="bulk-count">{checkedIds.length} selected</span>
            <button
              type="button"
              className="icon-btn"
              title="Archive (E)"
              aria-label="Archive selected messages"
              disabled={bulkBusy}
              onClick={archiveChecked}
            >
              <Icon name="archive" size={15} />
            </button>
            <button
              type="button"
              className="icon-btn"
              title="Delete (Del)"
              aria-label="Delete selected messages"
              disabled={bulkBusy}
              onClick={deleteChecked}
            >
              <Icon name="trash" size={15} />
            </button>
            <details className="quick-wrap">
              <summary
                className="icon-btn"
                title="Move to folder"
                aria-label="Move selected messages to a folder"
              >
                <Icon name="folder" size={15} />
              </summary>
              <div className="quick-menu">
                <div className="quick-menu-head">Move {checkedIds.length} to</div>
                {moveTargets.map((folder) => (
                  <button
                    key={folder.id}
                    type="button"
                    className="quick-item"
                    style={{ paddingLeft: 8 + folder.depth * 12 }}
                    disabled={bulkBusy}
                    onClick={(event) => {
                      event.currentTarget.closest('details')?.removeAttribute('open')
                      void runBulk(`moved to ${folder.displayName}`, (id) =>
                        api.moveMessage(context, id, folder.id)
                      )
                    }}
                  >
                    <span>{folder.displayName}</span>
                  </button>
                ))}
                {!moveTargets.length ? <div className="quick-menu-head">No other folders</div> : null}
              </div>
            </details>
            <button
              type="button"
              className="icon-btn"
              title="Clear selection"
              aria-label="Clear selection"
              onClick={() => setCheckedIds([])}
            >
              <Icon name="close" size={15} />
            </button>
          </div>
        ) : null}

        <div className="message-list" ref={listTop}>
          {loading ? (
            <div className="spinner-row">
              <span className="spinner" aria-hidden="true" />
              <span className="muted small">Loading messages…</span>
            </div>
          ) : null}
          {!loading && !page.items.length ? (
            <div className="empty-state">
              <Icon name="inbox" size={30} />
              <strong>{searching ? 'No matches' : 'Nothing here'}</strong>
              <span>
                {searching
                  ? 'Try different words or a wider date range.'
                  : 'This folder is empty.'}
              </span>
            </div>
          ) : null}
          {page.items.map((item) => {
            const flags = item.conversationId ? threadFlags[item.conversationId] : undefined
            const fromSelf = item.from.address.trim().toLowerCase() === selfAddress
            // Search spans every folder, so sent hits fall back to the same rule one row at a time.
            const toLine =
              sentView || (searching && fromSelf) ? recipientSummary(item.toRecipients, 2) : ''
            const replied = Boolean(flags?.repliedAt) && !fromSelf
            const forwarded = Boolean(flags?.forwardedAt) && !fromSelf
            const checked = checkedIds.includes(item.id)
            return (
              <div key={item.id} className={`msg-row ${checked ? 'checked' : ''}`}>
                <button
                  type="button"
                  className={`msg-check ${checked ? 'on' : ''}`}
                  role="checkbox"
                  aria-checked={checked}
                  aria-label={`Select ${item.subject || 'message'}`}
                  title={checked ? 'Deselect' : 'Select'}
                  onClick={() => toggleChecked(item.id)}
                >
                  {checked ? <Icon name="check" size={11} /> : null}
                </button>
                <button
                  type="button"
                  className={`msg ${item.isRead ? '' : 'unread'} ${
                    selectedId === item.id ? 'selected' : ''
                  } ${draggingId === item.id ? 'dragging' : ''}`}
                  data-msg-id={item.id}
                  onClick={() => {
                    setSelectedId(item.id)
                    if (draftView) void openDraft(item)
                  }}
                  draggable
                  onDragStart={(event) => startDrag(event, item)}
                  onDragEnd={() => setDraggingId(null)}
                >
                  {!item.isRead ? <span className="unread-dot" /> : null}
                  <div className="msg-top">
                    <span
                      className="msg-from"
                      title={
                        toLine
                          ? `To: ${item.toRecipients.map(addressLabel).join(', ')}`
                          : addressLabel(item.from)
                      }
                    >
                      {toLine || displayName(item.from)}
                    </span>
                    <span className="msg-flags">
                      {replied && flags?.repliedAt ? (
                        <span
                          className="msg-flag replied"
                          title={`You replied ${formatListDate(flags.repliedAt)}`}
                        >
                          <Icon name="reply" size={15} />
                        </span>
                      ) : null}
                      {forwarded && flags?.forwardedAt ? (
                        <span
                          className="msg-flag forwarded"
                          title={`You forwarded ${formatListDate(flags.forwardedAt)}`}
                        >
                          <Icon name="forward" size={15} />
                        </span>
                      ) : null}
                      {item.importance === 'high' ? (
                        <span className="msg-flag important" title="High importance">
                          <Icon name="flag" size={15} />
                        </span>
                      ) : null}
                      {item.hasAttachments ? (
                        <span className="msg-flag paperclip" title="Has attachments">
                          <Icon name="paperclip" size={15} />
                        </span>
                      ) : null}
                    </span>
                    <span className="msg-date">{formatListDate(item.receivedDateTime)}</span>
                  </div>
                  <div className="msg-subject-row">
                    <div className="msg-subject">{item.subject}</div>
                    {/* Search spans every folder, so each hit says which one it came from. */}
                    {searching && item.parentFolderName ? (
                      <span className="msg-folder" title={`In ${item.parentFolderName}`}>
                        <Icon name="folder" size={11} />
                        <span className="msg-folder-name">{item.parentFolderName}</span>
                      </span>
                    ) : null}
                  </div>
                  {item.categories?.length ? (
                    <div className="msg-categories">
                      {item.categories.slice(0, 3).map((name) => (
                        <span className="msg-category" key={name} title={name}>
                          {name}
                        </span>
                      ))}
                      {item.categories.length > 3 ? (
                        <span className="msg-category more" title={item.categories.join(', ')}>
                          +{item.categories.length - 3}
                        </span>
                      ) : null}
                    </div>
                  ) : null}
                  <div className="msg-preview">{item.bodyPreview}</div>
                </button>
              </div>
            )
          })}
          {page.nextLink ? (
            <div className="list-footer">
              <button type="button" className="btn small" onClick={loadMore} disabled={loadingMore}>
                {loadingMore ? 'Loading…' : 'Load more'}
              </button>
            </div>
          ) : null}
        </div>
      </section>

      <ReadingPane
        context={context}
        message={message}
        loading={messageLoading}
        onCompose={onCompose}
        onEditDraft={draftView ? onEditDraft : undefined}
        onDelete={deleteSelected}
        onArchive={() => void archiveSelected()}
        onToggleFlag={toggleFlag}
        onMarkUnread={markUnread}
        onReportJunk={() => void reportMessage('junk')}
        onReportPhishing={() => void reportMessage('phishing')}
        quickActions={quickActions}
        onRunQuickAction={(id) => void runQuickAction(id)}
        onMessageChanged={() => setTick((value) => value + 1)}
        trustedSenders={trustedSenders}
        onTrustSender={trustSender}
        selfAddress={selfAddress}
        onOpenMessage={(id) => setSelectedId(id)}
        onThreadInfo={noteThread}
        refreshToken={refreshToken}
      />
    </div>
  )
}
