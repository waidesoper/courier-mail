/**
 * Makes Courier the browser's mailto: handler where extensions cannot yet register one declaratively:
 * a click on a mailto: link is taken over here and handed to the background worker, which opens (or
 * focuses) the app with a compose window for that link.
 */
function mailtoAnchor(event: MouseEvent): HTMLAnchorElement | null {
  if (event.defaultPrevented || event.button !== 0) return null
  // Modified clicks belong to the page or the browser, not to us.
  if (event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return null
  const target = event.target
  if (!(target instanceof Element)) return null
  const anchor = target.closest('a[href]')
  if (!(anchor instanceof HTMLAnchorElement)) return null
  const href = anchor.getAttribute('href')?.trim() ?? ''
  return /^mailto:/i.test(href) ? anchor : null
}

document.addEventListener(
  'click',
  (event) => {
    const anchor = mailtoAnchor(event)
    if (!anchor) return
    event.preventDefault()
    event.stopImmediatePropagation()
    try {
      chrome.runtime.sendMessage({ type: 'mailto:compose', url: anchor.getAttribute('href')!.trim() })
    } catch {
      // The extension was reloaded under this page; there is nothing left to hand the link to.
    }
  },
  true
)
