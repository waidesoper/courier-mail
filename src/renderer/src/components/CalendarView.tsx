import { useEffect, useMemo, useRef, useState } from 'react'
import type { AccountConfig, CalendarEvent, CalendarSource, MailboxContext } from '@shared/types'
import { api, errorMessage } from '../api'
import {
  addDays,
  escapeHtml,
  formatLongDay,
  formatMonthYear,
  formatTime,
  isSameDay,
  localKey,
  parseRecipients,
  startOfDay,
  startOfMonth,
  startOfWeek
} from '../utils'
import { Icon } from './Icons'
import { useToast } from './Toast'
import { Modal, Spinner } from './ui'

type Props = {
  account: AccountConfig
  mailbox: string
}

const WEEKDAYS = Array.from({ length: 7 }, (_, index) =>
  new Date(2024, 0, 7 + index).toLocaleDateString(undefined, { weekday: 'short' })
)

function eventTime(event: CalendarEvent): string {
  if (event.isAllDay) return 'All day'
  return `${formatTime(event.start)} – ${formatTime(event.end)}`
}

/**
 * The postal address Graph keeps beside the location name, unless the organiser already wrote the
 * whole address into the name — then showing it twice would only add noise.
 */
function eventAddress(event: CalendarEvent): string {
  const address = event.locationAddress.trim()
  if (!address) return ''
  const written = event.location.trim().toLowerCase().replace(/\s+/g, ' ')
  return written.includes(address.toLowerCase().replace(/\s+/g, ' ')) ? '' : address
}

/**
 * The place lines to show for an event. When the postal address repeats the location name — a
 * booking whose notes hold the full version of "12 Thomas St" — only the address is kept.
 */
function eventPlace(event: CalendarEvent): { name: string; address: string } {
  const name = event.location.trim()
  const address = eventAddress(event)
  const repeats = name.length > 0 && address.toLowerCase().includes(name.toLowerCase())
  return { name: repeats ? '' : name, address }
}

/** A Google Maps search for the event's place: the exact point when Graph has coordinates. */
function mapsUrl(event: CalendarEvent): string {
  const query = event.locationPoint
    ? `${event.locationPoint.latitude},${event.locationPoint.longitude}`
    : event.location.trim() || event.locationAddress.trim()
  return `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(query)}`
}

/** Online meeting names and links are locations, but not places a map can find. */
function mappable(event: CalendarEvent): boolean {
  if (event.locationPoint) return true
  const place = event.location.trim() || event.locationAddress.trim()
  if (!place) return false
  return !/^(?:microsoft teams|teams|zoom|webex|google meet)\b/i.test(place) && !/^https?:/i.test(place)
}

/** Height of one hour in the week grid, in pixels; labels and event offsets both derive from it. */
const HOUR_HEIGHT = 44
const DAY_MINUTES = 24 * 60
const HOURS = Array.from({ length: 24 }, (_, hour) => hour)

function hourLabel(hour: number): string {
  return new Date(2024, 0, 7, hour).toLocaleTimeString(undefined, { hour: 'numeric' })
}

/** Minutes from local midnight for an event edge, clamped to the day the event is drawn in. */
function minutesOnDay(iso: string, day: Date, edge: 'start' | 'end'): number {
  const minutes = Math.round((new Date(iso).getTime() - startOfDay(day).getTime()) / 60_000)
  if (edge === 'start') return Math.min(DAY_MINUTES, Math.max(0, minutes))
  return Math.min(DAY_MINUTES, Math.max(0, minutes))
}

type LaidOutEvent = {
  event: CalendarEvent
  top: number
  height: number
  /** Percentages of the day column, so overlapping events share the width. */
  left: string
  width: string
}

/**
 * Places a day's timed events on the time grid. Events that overlap are spread across equal
 * columns within their cluster, the way a week view is normally read.
 */
function layOutDay(items: CalendarEvent[], day: Date): LaidOutEvent[] {
  const entries = items
    .filter((event) => !event.isAllDay)
    .map((event) => {
      const start = minutesOnDay(event.start, day, 'start')
      const end = Math.max(start + 15, minutesOnDay(event.end, day, 'end'))
      return { event, start, end }
    })
    .filter((entry) => entry.end > 0 && entry.start < DAY_MINUTES)
    .sort((a, b) => a.start - b.start || b.end - a.end)

  const laidOut: LaidOutEvent[] = []
  let cluster: typeof entries = []
  let clusterEnd = -1

  const flush = () => {
    if (!cluster.length) return
    const laneEnds: number[] = []
    const lanes = cluster.map((entry) => {
      let lane = laneEnds.findIndex((end) => end <= entry.start)
      if (lane === -1) {
        lane = laneEnds.length
        laneEnds.push(entry.end)
      } else {
        laneEnds[lane] = entry.end
      }
      return lane
    })
    const total = laneEnds.length
    cluster.forEach((entry, index) => {
      const lane = lanes[index] ?? 0
      laidOut.push({
        event: entry.event,
        top: (entry.start / 60) * HOUR_HEIGHT,
        height: Math.max(20, ((entry.end - entry.start) / 60) * HOUR_HEIGHT - 2),
        left: `calc(${(lane / total) * 100}% + 2px)`,
        width: `calc(${100 / total}% - 5px)`
      })
    })
    cluster = []
    clusterEnd = -1
  }

  for (const entry of entries) {
    // A new cluster starts once an event no longer touches the block already being laid out.
    if (cluster.length && entry.start >= clusterEnd) flush()
    cluster.push(entry)
    clusterEnd = Math.max(clusterEnd, entry.end)
  }
  flush()
  return laidOut
}

function NewEventDialog({
  context,
  date,
  onClose,
  onCreated
}: {
  context: MailboxContext
  date: Date
  onClose: () => void
  onCreated: () => void
}) {
  const [subject, setSubject] = useState('')
  const [dateValue, setDateValue] = useState(localKey(date))
  const [allDay, setAllDay] = useState(false)
  const [startTime, setStartTime] = useState('09:00')
  const [endTime, setEndTime] = useState('09:30')
  const [location, setLocation] = useState('')
  const [attendees, setAttendees] = useState('')
  const [body, setBody] = useState('')
  const [error, setError] = useState<string | null>(null)
  const [saving, setSaving] = useState(false)

  const create = async () => {
    setError(null)
    if (!dateValue) {
      setError('Pick a date.')
      return
    }
    const start = allDay ? new Date(`${dateValue}T00:00:00`) : new Date(`${dateValue}T${startTime}:00`)
    const end = allDay ? new Date(`${dateValue}T23:59:00`) : new Date(`${dateValue}T${endTime}:00`)
    if (Number.isNaN(start.getTime()) || Number.isNaN(end.getTime())) {
      setError('Enter a valid date and time.')
      return
    }
    if (end <= start) {
      setError('The end time must be after the start time.')
      return
    }
    setSaving(true)
    try {
      await api.createEvent(context, {
        subject: subject.trim() || '(no subject)',
        start: start.toISOString(),
        end: end.toISOString(),
        isAllDay: allDay,
        location,
        bodyHtml: escapeHtml(body).replace(/\r?\n/g, '<br>'),
        attendees: parseRecipients(attendees).map((item) => item.address)
      })
      onCreated()
      onClose()
    } catch (createError) {
      setError(errorMessage(createError))
    } finally {
      setSaving(false)
    }
  }

  return (
    <Modal
      title="New event"
      onClose={onClose}
      footer={
        <>
          <button type="button" className="btn primary" onClick={create} disabled={saving}>
            {saving ? 'Saving…' : 'Create event'}
          </button>
          <button type="button" className="btn ghost" onClick={onClose}>
            Cancel
          </button>
        </>
      }
    >
      <div style={{ padding: '14px 18px 18px' }}>
        <div className="field">
          <label htmlFor="event-subject">Title</label>
          <input
            id="event-subject"
            value={subject}
            placeholder="Event title"
            onChange={(event) => setSubject(event.target.value)}
          />
        </div>
        <div className="field-stack">
          <div className="row wrap" style={{ gap: 10 }}>
            <label style={{ width: 130 }}>
              Date
              <input
                className="input"
                type="date"
                value={dateValue}
                onChange={(event) => setDateValue(event.target.value)}
              />
            </label>
            <label className="row" style={{ gap: 6, fontWeight: 600, fontSize: 12.5, color: 'var(--text-2)' }}>
              <input type="checkbox" checked={allDay} onChange={(event) => setAllDay(event.target.checked)} />
              All day
            </label>
          </div>
          {!allDay ? (
            <div className="row" style={{ gap: 10 }}>
              <label style={{ width: 130 }}>
                Start
                <input
                  className="input"
                  type="time"
                  value={startTime}
                  onChange={(event) => setStartTime(event.target.value)}
                />
              </label>
              <label style={{ width: 130 }}>
                End
                <input
                  className="input"
                  type="time"
                  value={endTime}
                  onChange={(event) => setEndTime(event.target.value)}
                />
              </label>
            </div>
          ) : null}
          <label>
            Location
            <input
              className="input"
              value={location}
              placeholder="Room or address"
              onChange={(event) => setLocation(event.target.value)}
            />
          </label>
          <label>
            Attendees
            <input
              className="input"
              value={attendees}
              placeholder="name@contoso.com; other@contoso.com"
              onChange={(event) => setAttendees(event.target.value)}
            />
          </label>
          <label>
            Notes
            <textarea
              className="input"
              rows={4}
              value={body}
              onChange={(event) => setBody(event.target.value)}
            />
          </label>
        </div>
        {error ? <div className="error-box">{error}</div> : null}
      </div>
    </Modal>
  )
}

/** The month/week toggle, remembered per account so the calendar opens the way it was left. */
function viewStorageKey(accountId: string): string {
  return `courier:calendarview:${accountId}`
}

function readViewMode(accountId: string): 'month' | 'week' {
  try {
    return localStorage.getItem(viewStorageKey(accountId)) === 'week' ? 'week' : 'month'
  } catch {
    return 'month'
  }
}

/** The month or week on screen, remembered separately per account and view. */
function periodStorageKey(accountId: string, mode: 'month' | 'week'): string {
  return `courier:calendarperiod:${accountId}:${mode}`
}

function writePeriod(accountId: string, mode: 'month' | 'week', date: Date): void {
  try {
    localStorage.setItem(periodStorageKey(accountId, mode), localKey(date))
  } catch {
    // Losing this preference is harmless.
  }
}

function readPeriod(accountId: string, mode: 'month' | 'week'): Date {
  const fallback = mode === 'month' ? startOfMonth(new Date()) : startOfWeek(new Date())
  try {
    const raw = localStorage.getItem(periodStorageKey(accountId, mode))
    if (!raw) return fallback
    const parsed = new Date(`${raw}T00:00:00`)
    if (Number.isNaN(parsed.getTime())) return fallback
    return mode === 'month' ? startOfMonth(parsed) : startOfWeek(parsed)
  } catch {
    return fallback
  }
}

export function CalendarView({ account, mailbox }: Props) {
  const context: MailboxContext = { accountId: account.id, mailbox }
  const { push } = useToast()
  const today = useMemo(() => startOfDay(new Date()), [])
  // Opens on the period last viewed in this account, or today's when there is none yet.
  const [cursor, setCursor] = useState<Date>(() => readPeriod(account.id, readViewMode(account.id)))
  const [selected, setSelected] = useState<Date>(today)
  const [events, setEvents] = useState<CalendarEvent[]>([])
  const [loading, setLoading] = useState(true)
  const [tick, setTick] = useState(0)
  const [showNew, setShowNew] = useState(false)
  const [mode, setModeState] = useState<'month' | 'week'>(() => readViewMode(account.id))
  const [calendars, setCalendars] = useState<CalendarSource[]>([])
  const [enabledKeys, setEnabledKeys] = useState<Set<string>>(() => new Set())
  const [calendarsLoaded, setCalendarsLoaded] = useState(false)
  const [inspecting, setInspecting] = useState<{ event: CalendarEvent; json: string } | null>(null)
  const [inspectingId, setInspectingId] = useState('')

  const setMode = (next: 'month' | 'week') => {
    if (next !== mode) {
      // Anchor the other view on the day in focus. A month start would otherwise drop Week view
      // onto the first week of the month instead of the week being looked at.
      const anchor =
        mode === 'month' &&
        (selected.getFullYear() !== cursor.getFullYear() || selected.getMonth() !== cursor.getMonth())
          ? cursor
          : selected
      const nextCursor = next === 'month' ? startOfMonth(anchor) : startOfWeek(anchor)
      setCursor(nextCursor)
      writePeriod(account.id, next, nextCursor)
    }
    setModeState(next)
    try {
      localStorage.setItem(viewStorageKey(account.id), next)
    } catch {
      // Losing this preference is harmless.
    }
  }

  // Switching accounts shows that account's own last view rather than carrying the other one over.
  const lastAccount = useRef(account.id)
  useEffect(() => {
    if (lastAccount.current === account.id) return
    lastAccount.current = account.id
    const nextMode = readViewMode(account.id)
    setModeState(nextMode)
    setCursor(readPeriod(account.id, nextMode))
  }, [account.id])

  const weekStart = useMemo(() => startOfWeek(cursor), [cursor])
  const weekDays = useMemo(
    () => Array.from({ length: 7 }, (_, index) => addDays(weekStart, index)),
    [weekStart]
  )
  const gridStart = useMemo(
    () => (mode === 'month' ? startOfWeek(startOfMonth(cursor)) : weekStart),
    [mode, cursor, weekStart]
  )
  const gridEnd = useMemo(() => addDays(gridStart, mode === 'month' ? 42 : 7), [gridStart, mode])
  const rangeKey = `${localKey(gridStart)}|${localKey(gridEnd)}`

  const step = (direction: number) => {
    const next =
      mode === 'month'
        ? new Date(cursor.getFullYear(), cursor.getMonth() + direction, 1)
        : addDays(startOfWeek(cursor), direction * 7)
    setCursor(next)
    writePeriod(account.id, mode, next)
  }

  const weekTitle = (start: Date) => {
    const end = addDays(start, 6)
    const from = start.toLocaleDateString(undefined, { month: 'short', day: 'numeric' })
    const to = end.toLocaleDateString(undefined, { month: 'short', day: 'numeric', year: 'numeric' })
    return `${from} – ${to}`
  }

  // Which calendars are shown is remembered per account and mailbox in the extension page.
  const storageKey = `courier:calendars:${account.id}:${mailbox || 'self'}`

  useEffect(() => {
    let alive = true
    setCalendarsLoaded(false)
    setCalendars([])
    api
      .listCalendars(context)
      .then((list) => {
        if (!alive) return
        setCalendars(list)
        let stored: string[] | null = null
        try {
          const raw = localStorage.getItem(storageKey)
          stored = raw ? (JSON.parse(raw) as string[]) : null
        } catch {
          stored = null
        }
        const keys = stored
          ? list.filter((calendar) => stored!.includes(calendar.key)).map((calendar) => calendar.key)
          : list.map((calendar) => calendar.key)
        setEnabledKeys(new Set(keys))
        setCalendarsLoaded(true)
      })
      .catch((error) => {
        if (!alive) return
        setCalendarsLoaded(true)
        push(errorMessage(error), 'error')
      })
    return () => {
      alive = false
    }
  }, [account.id, mailbox])

  const sources = useMemo(
    () => calendars.filter((calendar) => enabledKeys.has(calendar.key)),
    [calendars, enabledKeys]
  )

  useEffect(() => {
    if (!calendarsLoaded) return
    if (!sources.length) {
      setEvents([])
      setLoading(false)
      return
    }
    let alive = true
    setLoading(true)
    api
      .listEvents(context, gridStart.toISOString(), gridEnd.toISOString(), sources)
      .then((result) => {
        if (alive) setEvents(result)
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
  }, [account.id, mailbox, rangeKey, tick, sources, calendarsLoaded])

  const colorByKey = useMemo(
    () => new Map(calendars.map((calendar) => [calendar.key, calendar.color])),
    [calendars]
  )
  const eventColor = (event: CalendarEvent) =>
    (event.calendarKey ? colorByKey.get(event.calendarKey) : undefined) ?? 'var(--accent)'

  const eventKey = (event: CalendarEvent) => `${event.calendarKey ?? ''}:${event.id}`

  /**
   * Shows one event exactly as Graph returns it, so a booking's address can be traced to its real
   * source. A calendar can belong to a delegated mailbox, so the request follows the event's
   * calendar key rather than the mailbox selected in the toolbar.
   */
  const inspectEvent = async (event: CalendarEvent) => {
    setInspectingId(eventKey(event))
    try {
      const source = event.calendarKey?.includes('|') ? event.calendarKey.split('|')[0]! : mailbox
      const data = await api.rawEvent(context, event.id, source)
      setInspecting({ event, json: JSON.stringify(data, null, 2) })
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setInspectingId('')
    }
  }

  const copyRaw = async (text: string) => {
    try {
      await navigator.clipboard.writeText(text)
      push('Graph data copied')
    } catch {
      push('Could not copy the Graph data', 'error')
    }
  }

  const toggleCalendar = (key: string) => {
    setEnabledKeys((current) => {
      const next = new Set(current)
      if (next.has(key)) next.delete(key)
      else next.add(key)
      try {
        localStorage.setItem(storageKey, JSON.stringify([...next]))
      } catch {
        // Losing this preference is harmless.
      }
      return next
    })
  }

  // Keep the agenda on a day that is actually visible when the week changes.
  useEffect(() => {
    if (mode !== 'week') return
    if (weekDays.some((day) => isSameDay(day, selected))) return
    const first = weekDays[0]
    if (first) setSelected(first)
  }, [mode, weekStart])

  const byDay = useMemo(() => {
    const map = new Map<string, CalendarEvent[]>()
    for (const event of events) {
      const key = localKey(new Date(event.start))
      const list = map.get(key) ?? []
      list.push(event)
      map.set(key, list)
    }
    for (const list of map.values()) {
      list.sort((a, b) => a.start.localeCompare(b.start))
    }
    return map
  }, [events])

  const laidOutByDay = useMemo(() => {
    const map = new Map<string, LaidOutEvent[]>()
    for (const day of weekDays) {
      const key = localKey(day)
      map.set(key, layOutDay(byDay.get(key) ?? [], day))
    }
    return map
  }, [byDay, weekDays])

  /** All-day events keep a row of their own above the time grid. */
  const allDayByDay = useMemo(() => {
    const map = new Map<string, CalendarEvent[]>()
    for (const event of events) {
      if (!event.isAllDay) continue
      const key = localKey(new Date(event.start))
      const list = map.get(key) ?? []
      list.push(event)
      map.set(key, list)
    }
    return map
  }, [events])

  const hasAllDay = useMemo(() => weekDays.some((day) => allDayByDay.has(localKey(day))), [weekDays, allDayByDay])

  const scrollRef = useRef<HTMLDivElement>(null)
  const scrolledFor = useRef('')
  // Open the week at the first event (or mid-morning) rather than at midnight.
  useEffect(() => {
    if (mode !== 'week') return
    const scroller = scrollRef.current
    if (!scroller || scrolledFor.current === rangeKey) return
    scrolledFor.current = rangeKey
    const hours = events.filter((event) => !event.isAllDay).map((event) => new Date(event.start).getHours())
    const earliest = hours.length ? Math.min(...hours) : 8
    scroller.scrollTop = Math.max(0, Math.min(earliest - 1, 20)) * HOUR_HEIGHT
  }, [mode, rangeKey, events])

  const days = useMemo(() => Array.from({ length: 42 }, (_, index) => addDays(gridStart, index)), [gridStart])
  const dayEvents = byDay.get(localKey(selected)) ?? []

  return (
    <div className="calendar">
      <div className="calendar-main">
        <div className="calendar-head">
          <button
            type="button"
            className="icon-btn"
            onClick={() => step(-1)}
            aria-label={mode === 'month' ? 'Previous month' : 'Previous week'}
          >
            <Icon name="chevronLeft" size={16} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={() => step(1)}
            aria-label={mode === 'month' ? 'Next month' : 'Next week'}
          >
            <Icon name="chevronRight" size={16} />
          </button>
          <div className="calendar-title">
            {mode === 'month' ? formatMonthYear(cursor) : weekTitle(weekStart)}
          </div>
          <button
            type="button"
            className="btn small ghost"
            onClick={() => {
              const next = mode === 'month' ? startOfMonth(new Date()) : startOfDay(new Date())
              setCursor(next)
              writePeriod(account.id, mode, next)
              setSelected(today)
            }}
          >
            Today
          </button>
          <div className="segmented" role="group" aria-label="Calendar view">
            <button
              type="button"
              className={mode === 'month' ? 'active' : ''}
              onClick={() => setMode('month')}
            >
              Month
            </button>
            <button
              type="button"
              className={mode === 'week' ? 'active' : ''}
              onClick={() => setMode('week')}
            >
              Week
            </button>
          </div>
          <div className="spacer" />
          {loading ? <span className="spinner" aria-hidden="true" /> : null}
          <button type="button" className="btn small primary" onClick={() => setShowNew(true)}>
            <Icon name="plus" size={14} /> New event
          </button>
        </div>

        {calendars.length > 1 ? (
          <div className="calendar-sources">
            {calendars.map((calendar) => (
              <label
                key={calendar.key}
                className={`calendar-toggle ${enabledKeys.has(calendar.key) ? 'on' : ''}`}
                title={[calendar.name, calendar.owner || calendar.mailbox].filter(Boolean).join(' · ')}
              >
                <input
                  type="checkbox"
                  checked={enabledKeys.has(calendar.key)}
                  onChange={() => toggleCalendar(calendar.key)}
                />
                <span className="calendar-dot" style={{ background: calendar.color }} />
                {calendar.name}
                {calendar.mailbox ? <span className="hint">{calendar.mailbox}</span> : null}
              </label>
            ))}
          </div>
        ) : null}

        {mode === 'month' ? (
          <>
        <div className="weekdays">
          {WEEKDAYS.map((day) => (
            <div className="weekday" key={day}>
              {day}
            </div>
          ))}
        </div>

        <div className="month-grid">
          {days.map((day) => {
            const list = byDay.get(localKey(day)) ?? []
            const outside = day.getMonth() !== cursor.getMonth()
            return (
              <button
                key={day.toISOString()}
                type="button"
                className={`day ${outside ? 'other' : ''} ${isSameDay(day, today) ? 'today' : ''} ${
                  isSameDay(day, selected) ? 'selected' : ''
                }`}
                onClick={() => setSelected(day)}
              >
                <span className="day-num">{day.getDate()}</span>
                {list.slice(0, 2).map((event) => (
                  <span
                    key={`${event.calendarKey ?? ''}:${event.id}`}
                    className={`event-chip ${outside ? 'muted-chip' : ''}`}
                    style={{ borderLeft: `3px solid ${eventColor(event)}` }}
                  >
                    {event.isAllDay ? '' : `${formatTime(event.start)} `}
                    {event.subject}
                  </span>
                ))}
                {list.length > 2 ? <span className="more-chip">+{list.length - 2} more</span> : null}
              </button>
            )
          })}
        </div>
          </>
        ) : (
          <div className="week-scroll" ref={scrollRef}>
            <div className="week-days-head">
              <div className="week-gutter-corner" aria-hidden="true" />
              {weekDays.map((day) => (
                <button
                  key={day.toISOString()}
                  type="button"
                  className={`week-day-head ${isSameDay(day, today) ? 'today' : ''} ${
                    isSameDay(day, selected) ? 'selected' : ''
                  }`}
                  onClick={() => setSelected(day)}
                >
                  <span className="weekday">
                    {day.toLocaleDateString(undefined, { weekday: 'short' })}
                  </span>
                  <span className="week-day-num">{day.getDate()}</span>
                </button>
              ))}
            </div>

            {hasAllDay ? (
              <div className="week-allday">
                <div className="week-allday-label">all-day</div>
                {weekDays.map((day) => (
                  <div className="week-allday-cell" key={day.toISOString()}>
                    {(allDayByDay.get(localKey(day)) ?? []).map((event) => (
                      <button
                        key={`${event.calendarKey ?? ''}:${event.id}`}
                        type="button"
                        className="week-allday-event"
                        style={{
                          borderLeftColor: eventColor(event),
                          background: `color-mix(in srgb, ${eventColor(event)} 16%, var(--surface))`
                        }}
                        onClick={() => setSelected(day)}
                        title={`${event.subject} · All day`}
                      >
                        {event.subject}
                      </button>
                    ))}
                  </div>
                ))}
              </div>
            ) : null}

            <div className="week-body" style={{ height: (DAY_MINUTES / 60) * HOUR_HEIGHT }}>
              <div className="week-hours" aria-hidden="true">
                {HOURS.map((hour) => (
                  <div className="week-hour" key={hour} style={{ height: HOUR_HEIGHT }}>
                    <span>{hour ? hourLabel(hour) : ''}</span>
                  </div>
                ))}
              </div>
              {weekDays.map((day) => (
                <div
                  key={day.toISOString()}
                  className={`week-day ${isSameDay(day, today) ? 'today' : ''} ${
                    isSameDay(day, selected) ? 'selected' : ''
                  }`}
                  onClick={() => setSelected(day)}
                >
                  {(laidOutByDay.get(localKey(day)) ?? []).map((placed) => (
                    <button
                      key={`${placed.event.calendarKey ?? ''}:${placed.event.id}`}
                      type="button"
                      className="week-event"
                      style={{
                        top: placed.top,
                        height: placed.height,
                        left: placed.left,
                        width: placed.width,
                        borderLeftColor: eventColor(placed.event),
                        background: `color-mix(in srgb, ${eventColor(placed.event)} 16%, var(--surface))`
                      }}
                      onClick={(event) => {
                        event.stopPropagation()
                        setSelected(day)
                      }}
                      title={[
                        `${formatTime(placed.event.start)} – ${formatTime(placed.event.end)}`,
                        placed.event.subject,
                        ...Object.values(eventPlace(placed.event))
                      ]
                        .filter(Boolean)
                        .join('\n')}
                    >
                      <span className="week-event-subject">{placed.event.subject}</span>
                      <span className="week-event-time">{formatTime(placed.event.start)}</span>
                    </button>
                  ))}
                </div>
              ))}
            </div>
          </div>
        )}
      </div>

      <aside className="agenda">
        <div className="agenda-head">
          <div className="agenda-title">{formatLongDay(selected)}</div>
          <div className="hint">{dayEvents.length ? `${dayEvents.length} event${dayEvents.length === 1 ? '' : 's'}` : 'No events'}</div>
        </div>
        <div className="agenda-list">
          {loading && !events.length ? <Spinner label="Loading calendar…" /> : null}
          {!loading && !dayEvents.length ? (
            <div className="empty-state" style={{ padding: '28px 10px' }}>
              <Icon name="calendar" size={26} />
              <strong>Nothing scheduled</strong>
              <span>Create an event for this day.</span>
            </div>
          ) : null}
          {dayEvents.map((event) => {
            const place = eventPlace(event)
            return (
              <div
                className="agenda-item"
                key={`${event.calendarKey ?? ''}:${event.id}`}
                style={{ borderLeft: `3px solid ${eventColor(event)}` }}
              >
                <div className="agenda-time">{eventTime(event)}</div>
                <div className="agenda-subject">{event.subject}</div>
                <div className="agenda-meta">
                  {place.name || place.address ? (
                    <span className="agenda-location">
                      <Icon name="pin" size={12} />
                      {mappable(event) ? (
                        <a
                          href={mapsUrl(event)}
                          target="_blank"
                          rel="noreferrer"
                          title="Open in Google Maps"
                        >
                          {place.name}
                          {place.name && place.address ? <br /> : null}
                          {place.address}
                        </a>
                      ) : (
                        <span>
                          {place.name}
                          {place.name && place.address ? <br /> : null}
                          {place.address}
                        </span>
                      )}
                    </span>
                  ) : null}
                  {event.organizer ? (
                    <span>
                      <Icon name="people" size={12} /> {event.organizer}
                    </span>
                  ) : null}
                  {event.attendees.length ? (
                    <span>
                      <Icon name="contacts" size={12} /> {event.attendees.length} attendee
                      {event.attendees.length === 1 ? '' : 's'}
                    </span>
                  ) : null}
                  {event.webLink ? (
                    <button
                      type="button"
                      className="btn small ghost"
                      style={{ alignSelf: 'flex-start', marginTop: 4 }}
                      onClick={() => api.openExternal(event.webLink).catch(() => undefined)}
                    >
                      <Icon name="external" size={13} /> Open in Outlook
                    </button>
                  ) : null}
                  <button
                    type="button"
                    className="btn small ghost"
                    style={{ alignSelf: 'flex-start', marginTop: 4 }}
                    onClick={() => void inspectEvent(event)}
                    disabled={inspectingId === eventKey(event)}
                    title="Show this event exactly as Microsoft Graph returns it"
                  >
                    {inspectingId === eventKey(event) ? 'Loading…' : 'Graph data'}
                  </button>
                </div>
              </div>
            )
          })}
        </div>
      </aside>

      {inspecting ? (
        <Modal
          title={`Graph data · ${inspecting.event.subject}`}
          onClose={() => setInspecting(null)}
          wide
          footer={
            <>
              <button type="button" className="btn" onClick={() => void copyRaw(inspecting.json)}>
                Copy JSON
              </button>
              <button type="button" className="btn ghost" onClick={() => setInspecting(null)}>
                Close
              </button>
            </>
          }
        >
          <div className="raw-event">
            <div className="raw-event-summary">
              Courier read the address as:{' '}
              <strong>{inspecting.event.locationAddress || 'nothing'}</strong>
            </div>
            <pre className="raw-event-json">{inspecting.json}</pre>
          </div>
        </Modal>
      ) : null}

      {showNew ? (
        <NewEventDialog
          context={context}
          date={selected}
          onClose={() => setShowNew(false)}
          onCreated={() => {
            setTick((value) => value + 1)
            push('Event created')
          }}
        />
      ) : null}
    </div>
  )
}
