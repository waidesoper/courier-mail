import { useEffect, useState } from 'react'
import type { MailboxContext, TaskInput, TaskItem, TaskList } from '@shared/types'
import { api, errorMessage } from '../api'
import { looksLikeMissingPermission } from '../utils'
import { Icon } from './Icons'
import { useToast } from './Toast'
import { Modal, Spinner } from './ui'

type Props = {
  context: MailboxContext
  /** The selected mailbox. To Do is personal, so a delegated mailbox is only mentioned in the hint. */
  mailbox: string
}

/** Open tasks by due date (undated last), completed ones at the end. Matches the worker's ordering. */
function sortTasks(items: TaskItem[]): TaskItem[] {
  const rank = (task: TaskItem) => (task.status === 'completed' ? 1 : 0)
  return [...items].sort((a, b) => {
    const byStatus = rank(a) - rank(b)
    if (byStatus) return byStatus
    if (a.due !== b.due) {
      if (!a.due) return 1
      if (!b.due) return -1
      return a.due.localeCompare(b.due)
    }
    return a.title.localeCompare(b.title)
  })
}

function startOfToday(): number {
  const today = new Date()
  today.setHours(0, 0, 0, 0)
  return today.getTime()
}

/** Due dates are calendar days, so they are compared as local midnights rather than UTC instants. */
function dueLabel(due: string): string {
  const day = new Date(`${due}T00:00:00`)
  const diff = Math.round((day.getTime() - startOfToday()) / 86_400_000)
  if (diff === 0) return 'Today'
  if (diff === 1) return 'Tomorrow'
  if (diff === -1) return 'Yesterday'
  return day.toLocaleDateString(undefined, { month: 'short', day: 'numeric' })
}

function isOverdue(due: string): boolean {
  return Boolean(due) && new Date(`${due}T00:00:00`).getTime() < startOfToday()
}


function TaskDialog({
  context,
  listId,
  task,
  onClose,
  onSaved
}: {
  context: MailboxContext
  listId: string
  /** null creates a new task; a task edits that item. */
  task: TaskItem | null
  onClose: () => void
  onSaved: (task: TaskItem) => void
}) {
  const [title, setTitle] = useState(task?.title ?? '')
  const [due, setDue] = useState(task?.due ?? '')
  const [importance, setImportance] = useState<TaskInput['importance']>(task?.importance ?? 'normal')
  const [notes, setNotes] = useState(task?.notes ?? '')
  const [error, setError] = useState<string | null>(null)
  const [saving, setSaving] = useState(false)

  const save = async () => {
    const clean = title.trim()
    if (!clean) {
      setError('Give the task a title.')
      return
    }
    setError(null)
    setSaving(true)
    const input: TaskInput = { title: clean, due, importance, notes }
    try {
      const saved = task
        ? await api.updateTask(context, listId, task.id, input)
        : await api.createTask(context, listId, input)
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
      title={task ? 'Edit task' : 'New task'}
      onClose={onClose}
      footer={
        <>
          <button type="button" className="btn primary" onClick={save} disabled={saving}>
            {saving ? 'Saving…' : task ? 'Save changes' : 'Add task'}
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
          if (event.key === 'Enter' && !saving && (event.target as HTMLElement).tagName !== 'TEXTAREA') {
            event.preventDefault()
            void save()
          }
        }}
      >
        <div className="field-stack">
          <label>
            Title
            <input
              className="input"
              value={title}
              placeholder="What needs doing?"
              autoFocus
              onChange={(event) => setTitle(event.target.value)}
            />
          </label>
          <div className="row wrap" style={{ gap: 10 }}>
            <label style={{ width: 170 }}>
              Due
              <input
                className="input"
                type="date"
                value={due}
                onChange={(event) => setDue(event.target.value)}
              />
            </label>
            <label style={{ width: 170 }}>
              Importance
              <select
                className="input"
                value={importance}
                onChange={(event) => setImportance(event.target.value as TaskInput['importance'])}
              >
                <option value="low">Low</option>
                <option value="normal">Normal</option>
                <option value="high">High</option>
              </select>
            </label>
          </div>
          <label>
            Notes
            <textarea
              className="input"
              rows={4}
              value={notes}
              onChange={(event) => setNotes(event.target.value)}
            />
          </label>
          {!task ? (
            <div className="hint">The task is added to the list you are viewing.</div>
          ) : null}
        </div>
        {error ? <div className="error-box" style={{ marginTop: 12 }}>{error}</div> : null}
      </div>
    </Modal>
  )
}

export function TasksView({ context, mailbox }: Props) {
  const { push } = useToast()
  const [lists, setLists] = useState<TaskList[]>([])
  const [listsLoading, setListsLoading] = useState(true)
  const [listsError, setListsError] = useState('')
  const [activeListId, setActiveListId] = useState('')
  const [tasks, setTasks] = useState<TaskItem[]>([])
  const [tasksLoading, setTasksLoading] = useState(false)
  const [tasksError, setTasksError] = useState('')
  const [editor, setEditor] = useState<{ listId: string; task: TaskItem | null } | null>(null)
  const [showCompleted, setShowCompleted] = useState(false)
  const [busyId, setBusyId] = useState('')

  const loadLists = () => {
    setListsLoading(true)
    setListsError('')
    api
      .taskLists(context)
      .then((result) => {
        setLists(result)
        setActiveListId((current) =>
          current && result.some((list) => list.id === current) ? current : (result[0]?.id ?? '')
        )
      })
      .catch((error) => setListsError(errorMessage(error)))
      .finally(() => setListsLoading(false))
  }

  useEffect(() => {
    loadLists()
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [context.accountId])

  useEffect(() => {
    if (!activeListId) {
      setTasks([])
      return
    }
    let alive = true
    setTasksLoading(true)
    setTasksError('')
    api
      .tasks(context, activeListId)
      .then((result) => {
        if (alive) setTasks(sortTasks(result))
      })
      .catch((error) => {
        if (alive) setTasksError(errorMessage(error))
      })
      .finally(() => {
        if (alive) setTasksLoading(false)
      })
    return () => {
      alive = false
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeListId, context.accountId])

  const activeList = lists.find((list) => list.id === activeListId) ?? null
  const openTasks = tasks.filter((task) => task.status !== 'completed')
  const doneTasks = tasks.filter((task) => task.status === 'completed')

  const saveTask = (saved: TaskItem) => {
    setTasks((current) => sortTasks([...current.filter((task) => task.id !== saved.id), saved]))
    push(editor?.task ? 'Task updated' : 'Task added')
  }

  const toggleComplete = async (task: TaskItem) => {
    setBusyId(task.id)
    try {
      const saved = await api.setTaskStatus(context, task.listId, task.id, task.status !== 'completed')
      setTasks((current) => sortTasks(current.map((item) => (item.id === saved.id ? saved : item))))
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setBusyId('')
    }
  }

  const removeTask = async (task: TaskItem) => {
    if (!window.confirm(`Delete “${task.title}”?`)) return
    setBusyId(task.id)
    try {
      await api.deleteTask(context, task.listId, task.id)
      setTasks((current) => current.filter((item) => item.id !== task.id))
      push('Task deleted')
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setBusyId('')
    }
  }

  const renderTask = (task: TaskItem) => {
    const complete = task.status === 'completed'
    const late = !complete && isOverdue(task.due)
    return (
      <div className={`task-row ${complete ? 'done' : ''}`} key={task.id}>
        <button
          type="button"
          className={`task-check ${complete ? 'on' : ''}`}
          role="checkbox"
          aria-checked={complete}
          aria-label={complete ? `Mark ${task.title} as not done` : `Complete ${task.title}`}
          title={complete ? 'Mark as not done' : 'Mark as done'}
          disabled={busyId === task.id}
          onClick={() => void toggleComplete(task)}
        >
          {complete ? <Icon name="check" size={12} /> : null}
        </button>
        <button
          type="button"
          className="task-main"
          onClick={() => setEditor({ listId: task.listId, task })}
          title="Edit task"
        >
          <span className="task-title-row">
            {task.importance === 'high' ? (
              <Icon name="flag" size={13} className="task-flag" />
            ) : null}
            <span className="task-name">{task.title}</span>
          </span>
          {task.notes ? <span className="task-note">{task.notes}</span> : null}
        </button>
        {task.due ? (
          <span className={`task-due ${late ? 'late' : ''}`} title={`Due ${task.due}${late ? ' (overdue)' : ''}`}>
            {dueLabel(task.due)}
          </span>
        ) : null}
        <button
          type="button"
          className="icon-btn task-delete"
          title="Delete task"
          aria-label={`Delete ${task.title}`}
          disabled={busyId === task.id}
          onClick={() => void removeTask(task)}
        >
          <Icon name="trash" size={14} />
        </button>
      </div>
    )
  }

  return (
    <div className="tasks">
      <aside className="task-lists">
        <div className="pane-head">
          <span className="pane-title">Tasks</span>
          <button
            type="button"
            className="icon-btn"
            title="Refresh"
            aria-label="Refresh"
            onClick={() => {
              loadLists()
              if (activeListId) {
                setTasksLoading(true)
                api
                  .tasks(context, activeListId)
                  .then((result) => setTasks(sortTasks(result)))
                  .catch((error) => setTasksError(errorMessage(error)))
                  .finally(() => setTasksLoading(false))
              }
            }}
          >
            <Icon name="refresh" size={15} />
          </button>
        </div>
        <div className="task-list-scroll">
          {lists.map((list) => (
            <button
              key={list.id}
              type="button"
              className={`task-list-btn ${list.id === activeListId ? 'active' : ''}`}
              onClick={() => {
                setActiveListId(list.id)
                setShowCompleted(false)
              }}
            >
              <Icon name={list.wellKnown === 'flaggedEmails' ? 'flag' : 'tasks'} size={16} />
              <span className="folder-name">{list.displayName}</span>
            </button>
          ))}
          {!listsLoading && !lists.length && !listsError ? (
            <div className="folder-hint">No task lists</div>
          ) : null}
          {listsLoading && !lists.length ? <Spinner label="Loading lists…" /> : null}
          {listsError ? <div className="folder-hint">{listsError}</div> : null}
        </div>
        <div className="hint task-lists-foot">
          {mailbox
            ? 'Your own Microsoft To Do lists — a delegated mailbox has no To Do of its own.'
            : 'Microsoft To Do lists from your account.'}
        </div>
      </aside>

      <section className="task-pane">
        <div className="task-head">
          <div>
            <h1 className="task-head-title">{activeList?.displayName ?? 'Tasks'}</h1>
            <div className="hint">
              {openTasks.length} open{doneTasks.length ? ` · ${doneTasks.length} completed` : ''}
            </div>
          </div>
          <div className="spacer" />
          <button
            type="button"
            className="btn primary small"
            disabled={!activeListId}
            onClick={() => setEditor({ listId: activeListId, task: null })}
          >
            <Icon name="plus" size={14} /> New task
          </button>
        </div>

        <div className="task-scroll">
          {listsError && !activeListId ? (
            <div className="error-box" style={{ marginTop: 14 }}>
              {listsError}
              {looksLikeMissingPermission(listsError) ? (
                <div className="hint" style={{ marginTop: 8 }}>
                  Tasks need the <span className="mono">Tasks.ReadWrite</span> permission. If you
                  signed in before it was added, sign out and sign in again from Settings.
                </div>
              ) : null}
            </div>
          ) : null}

          {tasksError ? (
            <div className="error-box" style={{ marginTop: 14 }}>
              {tasksError}
              {looksLikeMissingPermission(tasksError) ? (
                <div className="hint" style={{ marginTop: 8 }}>
                  Tasks need the <span className="mono">Tasks.ReadWrite</span> permission. If you
                  signed in before it was added, sign out and sign in again from Settings.
                </div>
              ) : null}
            </div>
          ) : null}

          {tasksLoading ? <Spinner label="Loading tasks…" /> : null}

          {!tasksLoading && !tasksError && !openTasks.length ? (
            <div className="empty-state">
              <Icon name="tasks" size={30} />
              <strong>{tasks.length ? 'All done' : 'No tasks here'}</strong>
              <span>
                {tasks.length ? 'Everything in this list is completed.' : 'Add a task to get started.'}
              </span>
            </div>
          ) : null}

          {openTasks.map(renderTask)}

          {doneTasks.length ? (
            <div className="task-completed">
              <button
                type="button"
                className="task-completed-toggle"
                aria-expanded={showCompleted}
                onClick={() => setShowCompleted((open) => !open)}
              >
                <Icon name={showCompleted ? 'chevronDown' : 'chevronRight'} size={12} />
                Completed ({doneTasks.length})
              </button>
              {showCompleted ? doneTasks.map(renderTask) : null}
            </div>
          ) : null}
        </div>
      </section>

      {editor ? (
        <TaskDialog
          context={context}
          listId={editor.listId}
          task={editor.task}
          onClose={() => setEditor(null)}
          onSaved={saveTask}
        />
      ) : null}
    </div>
  )
}
