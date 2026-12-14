import { useEffect, useMemo, useRef, useState } from 'react'
import { hasRemoteImages, sanitizeEmailHtml } from '../utils'

function buildDocument(html: string, allowRemoteImages: boolean): string {
  const images = allowRemoteImages ? 'data: cid: http: https:' : 'data: cid:'
  return `<!doctype html>
<html><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src ${images}; style-src 'unsafe-inline'; font-src ${images};">
<base target="_blank">
<style>
  html, body { margin: 0; padding: 0; }
  body {
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Arial, sans-serif;
    font-size: 14px; line-height: 1.5; color: #14202f; background: #ffffff;
    padding: 18px 20px 28px; overflow-wrap: break-word;
  }
  img { max-width: 100%; height: auto; }
  table { max-width: 100%; }
  a { color: #0f6cbd; }
  blockquote { margin: 8px 0; padding-left: 12px; border-left: 3px solid #d6dee9; color: #4b5a6e; }
  pre { white-space: pre-wrap; }
</style></head>
<body>${html}</body></html>`
}

export function HtmlView({
  html,
  trusted = false,
  onTrustSender
}: {
  html: string
  /** A trusted sender's remote images load straight away, with no privacy banner. */
  trusted?: boolean
  onTrustSender?: () => void
}) {
  const [showImages, setShowImages] = useState(trusted)
  const frame = useRef<HTMLIFrameElement>(null)
  const clean = useMemo(() => sanitizeEmailHtml(html), [html])
  const document = useMemo(() => buildDocument(clean, showImages), [clean, showImages])
  const blockedImages = useMemo(() => hasRemoteImages(clean), [clean])

  useEffect(() => {
    setShowImages(trusted)
  }, [html, trusted])

  useEffect(() => {
    const element = frame.current
    if (!element) return
    const resize = () => {
      try {
        const doc = element.contentDocument
        if (!doc?.body) return
        element.style.height = `${doc.body.scrollHeight + 8}px`
      } catch {
        // Cross-origin content can't be measured; leave the CSS min-height.
      }
    }
    resize()
    const timer = window.setTimeout(resize, 350)
    window.addEventListener('resize', resize)
    return () => {
      window.clearTimeout(timer)
      window.removeEventListener('resize', resize)
    }
  }, [document])

  return (
    <>
      {blockedImages && !showImages ? (
        <div className="image-banner">
          <span>Remote images are blocked to protect your privacy.</span>
          {onTrustSender ? (
            <button type="button" className="btn small ghost" onClick={onTrustSender}>
              Always trust this sender
            </button>
          ) : null}
          <button type="button" className="btn small ghost" onClick={() => setShowImages(true)}>
            Show images
          </button>
        </div>
      ) : null}
      <iframe
        ref={frame}
        className="email-frame"
        title="Message body"
        srcDoc={document}
        sandbox="allow-same-origin allow-popups allow-popups-to-escape-sandbox"
        onLoad={() => {
          const element = frame.current
          if (!element) return
          try {
            const body = element.contentDocument?.body
            if (body) element.style.height = `${body.scrollHeight + 8}px`
          } catch {
            // ignore
          }
        }}
      />
    </>
  )
}
