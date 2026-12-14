import {
  useEffect,
  useMemo,
  useRef,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
  type ReactNode
} from 'react'
import type { EmailAddress, RecipientSuggestion } from '@shared/types'
import type { RecipientState } from '../types'
import { isEmailAddress, parseRecipients } from '../utils'
import { Icon } from './Icons'

type Props = {
  id: string
  label: string
  value: RecipientState
  onChange: (next: RecipientState) => void
  suggestions: RecipientSuggestion[]
  /** Rendered after the box, e.g. the composer's Cc/Bcc toggle. */
  trailing?: ReactNode
  /** Focus the input on mount, for a new message whose first job is a recipient. */
  autoFocus?: boolean
}

/** How many matches the menu offers while typing, and how many when nothing is typed yet. */
const MAX_SUGGESTIONS = 8
const IDLE_SUGGESTIONS = 6

/**
 * To/Cc/Bcc input: every address becomes a chip, and typing offers contacts and people this
 * mailbox has written to. Suggestions are filtered locally, so keystrokes never hit Graph.
 */
export function RecipientField({ id, label, value, onChange, suggestions, trailing, autoFocus }: Props) {
  const { list: recipients, draft } = value
  const [open, setOpen] = useState(false)
  const [active, setActive] = useState(0)
  const input = useRef<HTMLInputElement>(null)
  // Focusing from code must not throw the suggestion menu open before anything is typed.
  const focusQuietly = useRef(false)

  useEffect(() => {
    if (!autoFocus) return
    focusQuietly.current = true
    input.current?.focus()
  }, [autoFocus])

  const matches = useMemo(() => {
    const chosen = new Set(recipients.map((item) => item.address.trim().toLowerCase()))
    const available = suggestions.filter((item) => !chosen.has(item.address.trim().toLowerCase()))
    const needle = draft.trim().toLowerCase()
    if (!needle) return available.slice(0, IDLE_SUGGESTIONS)
    return available
      .filter(
        (item) => item.name.toLowerCase().includes(needle) || item.address.toLowerCase().includes(needle)
      )
      .slice(0, MAX_SUGGESTIONS)
  }, [draft, recipients, suggestions])

  /** The chips plus any new, well-formed addresses that are not already there. */
  const withAdded = (items: EmailAddress[]): EmailAddress[] => {
    const next = [...recipients]
    for (const item of items) {
      const address = item.address.trim()
      if (!isEmailAddress(address)) continue
      if (next.some((existing) => existing.address.trim().toLowerCase() === address.toLowerCase())) continue
      next.push({ name: item.name.trim(), address })
    }
    return next
  }

  const commitDraft = () => {
    const parsed = parseRecipients(draft).filter((item) => isEmailAddress(item.address))
    if (!parsed.length) return
    onChange({ list: withAdded(parsed), draft: '' })
  }

  const pick = (suggestion: RecipientSuggestion) => {
    onChange({ list: withAdded([{ name: suggestion.name, address: suggestion.address }]), draft: '' })
    setActive(0)
    setOpen(false)
    input.current?.focus()
  }

  const remove = (address: string) => {
    onChange({
      list: recipients.filter((item) => item.address.trim().toLowerCase() !== address.trim().toLowerCase()),
      draft
    })
    input.current?.focus()
  }

  const onKeyDown = (event: ReactKeyboardEvent<HTMLInputElement>) => {
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      if (!matches.length) return
      event.preventDefault()
      if (!open) {
        setOpen(true)
        setActive(event.key === 'ArrowDown' ? 0 : matches.length - 1)
        return
      }
      const step = event.key === 'ArrowDown' ? 1 : -1
      setActive((current) => (current + step + matches.length) % matches.length)
      return
    }
    if (event.key === 'Enter') {
      event.preventDefault()
      const suggestion = open ? matches[active] : undefined
      if (suggestion) pick(suggestion)
      else commitDraft()
      return
    }
    if (event.key === 'Tab' && open) {
      const suggestion = matches[active]
      if (suggestion) {
        event.preventDefault()
        pick(suggestion)
      }
      return
    }
    if (event.key === 'Escape' && open) {
      // The composer closes itself on Escape; while this menu is open Escape only closes it.
      event.preventDefault()
      event.stopPropagation()
      setOpen(false)
      return
    }
    if (event.key === 'Backspace' && !draft && recipients.length) {
      const last = recipients[recipients.length - 1]
      if (last) remove(last.address)
    }
  }

  const onInput = (text: string) => {
    setOpen(true)
    setActive(0)
    const parts = text.split(/[,;]+/)
    if (parts.length === 1) {
      onChange({ list: recipients, draft: text })
      return
    }
    // A separator completes everything before it; whatever follows is still being typed.
    const rest = parts.pop() ?? ''
    onChange({ list: withAdded(parseRecipients(parts.join(','))), draft: rest.trimStart() })
  }

  const showMenu = open && matches.length > 0

  return (
    <div className="recipient-field">
      <label htmlFor={id}>{label}</label>
      <div className="recipient-box">
        {recipients.map((item) => (
          <span className="recipient-chip" key={item.address.toLowerCase()} title={item.address}>
            <span className="recipient-chip-name">{item.name || item.address}</span>
            <button
              type="button"
              className="recipient-chip-remove"
              aria-label={`Remove ${item.address}`}
              onClick={() => remove(item.address)}
            >
              <Icon name="close" size={11} />
            </button>
          </span>
        ))}
        <input
          id={id}
          ref={input}
          value={draft}
          autoComplete="off"
          role="combobox"
          aria-expanded={showMenu}
          aria-autocomplete="list"
          aria-controls={`${id}-suggestions`}
          aria-activedescendant={showMenu ? `${id}-option-${active}` : undefined}
          placeholder={recipients.length ? '' : 'name@example.com'}
          onChange={(event) => onInput(event.target.value)}
          onKeyDown={onKeyDown}
          onFocus={() => {
            if (focusQuietly.current) {
              focusQuietly.current = false
              return
            }
            setOpen(true)
          }}
          onBlur={() => {
            commitDraft()
            setOpen(false)
          }}
        />
        {showMenu ? (
          <div
            className="recipient-menu"
            id={`${id}-suggestions`}
            role="listbox"
            aria-label={`${label} suggestions`}
          >
            {matches.map((item, index) => (
              <button
                key={item.address}
                type="button"
                id={`${id}-option-${index}`}
                role="option"
                tabIndex={-1}
                aria-selected={index === active}
                className={`recipient-option ${index === active ? 'active' : ''}`}
                // Keeping focus on the input lets the click land before the field blurs.
                onMouseDown={(event) => event.preventDefault()}
                onMouseEnter={() => setActive(index)}
                onClick={() => pick(item)}
              >
                <span className="recipient-option-main">
                  <span className="recipient-option-name">{item.name}</span>
                  <span className="recipient-option-address">{item.address}</span>
                </span>
              </button>
            ))}
          </div>
        ) : null}
      </div>
      {trailing}
    </div>
  )
}
