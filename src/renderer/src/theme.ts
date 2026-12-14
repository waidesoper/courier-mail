import { useEffect, useState } from 'react'

export type Theme = 'light' | 'dark'

/** The extension page's own origin keeps the choice across sessions. */
const STORAGE_KEY = 'courier:theme'
const DARK_QUERY = '(prefers-color-scheme: dark)'

function systemTheme(): Theme {
  return window.matchMedia(DARK_QUERY).matches ? 'dark' : 'light'
}

function storedTheme(): Theme | null {
  try {
    const value = localStorage.getItem(STORAGE_KEY)
    return value === 'light' || value === 'dark' ? value : null
  } catch {
    // Storage can be refused, in which case the OS preference still works for this session.
    return null
  }
}

function paint(theme: Theme): void {
  document.documentElement.dataset.theme = theme
}

/** Applies the stored choice, or the OS preference when there is none, before the first render. */
export function startTheme(): void {
  paint(storedTheme() ?? systemTheme())
}

/**
 * The appearance in use and a switch for it. Until the user picks one the page follows the OS, so a
 * change made in the OS while Courier is open changes it here too.
 */
export function useTheme(): { theme: Theme; toggle: () => void } {
  const [theme, setTheme] = useState<Theme>(() => storedTheme() ?? systemTheme())

  useEffect(() => {
    paint(theme)
  }, [theme])

  // Only while there is no stored choice: once one exists the listening stops, or the OS would undo it.
  useEffect(() => {
    if (storedTheme()) return
    const query = window.matchMedia(DARK_QUERY)
    const onChange = () => setTheme(query.matches ? 'dark' : 'light')
    query.addEventListener('change', onChange)
    return () => query.removeEventListener('change', onChange)
  }, [theme])

  const toggle = () => {
    const next = theme === 'dark' ? 'light' : 'dark'
    try {
      localStorage.setItem(STORAGE_KEY, next)
    } catch {
      // Without storage the choice lasts for this session.
    }
    setTheme(next)
  }

  return { theme, toggle }
}
