import type { ReactNode } from 'react'
import { avatarHue, initials } from '../utils'
import { Icon } from './Icons'

export function Spinner({ label }: { label?: string }) {
  return (
    <div className="spinner-row">
      <span className="spinner" aria-hidden="true" />
      {label ? <span className="muted small">{label}</span> : null}
    </div>
  )
}

export function Avatar({ name, size = 32 }: { name: string; size?: number }) {
  const hue = avatarHue(name || '?')
  return (
    <span
      className="avatar"
      style={{
        width: size,
        height: size,
        fontSize: Math.max(10, Math.round(size * 0.36)),
        background: `hsl(${hue} 62% 46%)`
      }}
      aria-hidden="true"
    >
      {initials(name)}
    </span>
  )
}

export function Modal({
  title,
  children,
  footer,
  onClose,
  wide
}: {
  title: string
  children: ReactNode
  footer?: ReactNode
  onClose: () => void
  wide?: boolean
}) {
  return (
    <div className="overlay" role="dialog" aria-modal="true" aria-label={title} onMouseDown={(event) => {
      if (event.target === event.currentTarget) onClose()
    }}>
      <div className={`composer ${wide ? 'wide' : ''}`}>
        <div className="composer-head">
          <strong>{title}</strong>
          <button type="button" className="icon-btn" onClick={onClose} aria-label="Close">
            <Icon name="close" size={16} />
          </button>
        </div>
        <div className="composer-scroll">{children}</div>
        {footer ? <div className="composer-foot">{footer}</div> : null}
      </div>
    </div>
  )
}
