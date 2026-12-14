import type { ReactNode } from 'react'

export type IconName =
  | 'mail'
  | 'calendar'
  | 'contacts'
  | 'tasks'
  | 'settings'
  | 'refresh'
  | 'reply'
  | 'replyAll'
  | 'forward'
  | 'trash'
  | 'archive'
  | 'flag'
  | 'paperclip'
  | 'search'
  | 'plus'
  | 'send'
  | 'close'
  | 'chevronLeft'
  | 'chevronRight'
  | 'chevronDown'
  | 'inbox'
  | 'folder'
  | 'external'
  | 'check'
  | 'clock'
  | 'pin'
  | 'download'
  | 'eye'
  | 'print'
  | 'bold'
  | 'italic'
  | 'underline'
  | 'bullets'
  | 'numbered'
  | 'link'
  | 'table'
  | 'image'
  | 'people'
  | 'shield'
  | 'junk'
  | 'phishing'
  | 'bolt'
  | 'template'
  | 'tag'
  | 'signout'
  | 'save'
  | 'pencil'
  | 'smile'
  | 'sun'
  | 'moon'

const paths: Record<IconName, ReactNode> = {
  mail: (
    <>
      <rect x="2.5" y="4.5" width="19" height="15" rx="2.5" />
      <path d="m3.5 6.5 8.5 6 8.5-6" />
    </>
  ),
  calendar: (
    <>
      <rect x="3" y="5" width="18" height="16" rx="2.5" />
      <path d="M3 10h18M8 3v4M16 3v4" />
    </>
  ),
  contacts: (
    <>
      <circle cx="9" cy="8.5" r="3.2" />
      <path d="M3.5 19.5c0-3.2 2.5-5.2 5.5-5.2s5.5 2 5.5 5.2" />
      <path d="M16 5.4a3 3 0 0 1 0 6M17.5 14.8c2.1.5 3.5 2.2 3.5 4.7" />
    </>
  ),
  tasks: (
    <>
      <path d="m3.5 6.5 2 2 3.5-3.5" />
      <path d="m3.5 15.5 2 2 3.5-3.5" />
      <path d="M12.5 7h8M12.5 16h8" />
    </>
  ),
  settings: (
    <>
      <circle cx="12" cy="12" r="3" />
      <path d="M19.4 15a1.7 1.7 0 0 0 .3 1.9l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.9-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.9.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.9 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.9l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.9.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.9-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.9V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z" />
    </>
  ),
  refresh: (
    <>
      <path d="M20 11a8 8 0 1 0-2.3 5.7" />
      <path d="M20 4v7h-7" />
    </>
  ),
  reply: (
    <>
      <path d="M9 7 4 12l5 5" />
      <path d="M4 12h8.5c4.5 0 7.5 2.4 7.5 6.5" />
    </>
  ),
  replyAll: (
    <>
      <path d="m8 7-5 5 5 5M13 7l-5 5 5 5" />
      <path d="M8 12h6c4.2 0 6 2.3 6 6" />
    </>
  ),
  forward: (
    <>
      <path d="m15 7 5 5-5 5" />
      <path d="M20 12h-8.5C7 12 4 14.4 4 18.5" />
    </>
  ),
  trash: (
    <>
      <path d="M4 7h16M9 7V4.5h6V7M6 7l1 13h10l1-13" />
      <path d="M10 11v5M14 11v5" />
    </>
  ),
  archive: (
    <>
      <rect x="3" y="4" width="18" height="4.5" rx="1.2" />
      <path d="M5 8.5V18a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8.5" />
      <path d="M10 12.5h4" />
    </>
  ),
  flag: (
    <>
      <path d="M5 21V4M5 4h11l-1.5 4L16 12H5" />
    </>
  ),
  paperclip: (
    <path d="M20 11.5 12 19.5a5 5 0 0 1-7-7l8.5-8.5a3.3 3.3 0 0 1 4.7 4.7l-8.5 8.5a1.7 1.7 0 0 1-2.4-2.4l7.8-7.8" />
  ),
  search: (
    <>
      <circle cx="11" cy="11" r="6.5" />
      <path d="m16 16 4.5 4.5" />
    </>
  ),
  plus: <path d="M12 5v14M5 12h14" />,
  send: <path d="M21 3 10.5 13.5M21 3l-6.5 18-4-8.5L2 8.5 21 3z" />,
  close: <path d="m6 6 12 12M18 6 6 18" />,
  chevronLeft: <path d="m14 5-7 7 7 7" />,
  chevronRight: <path d="m10 5 7 7-7 7" />,
  chevronDown: <path d="m5 9 7 7 7-7" />,
  inbox: (
    <>
      <path d="M3 13h5l1.5 2.5h5L16 13h5" />
      <path d="M5.5 4.5h13L21 13v5a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-5l2.5-8.5z" />
    </>
  ),
  folder: <path d="M3 7.5A2 2 0 0 1 5 5.5h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-10z" />,
  external: (
    <>
      <path d="M14 4h6v6M20 4l-9 9" />
      <path d="M18 14v4.5a1.5 1.5 0 0 1-1.5 1.5H5.5A1.5 1.5 0 0 1 4 18.5V7.5A1.5 1.5 0 0 1 5.5 6H10" />
    </>
  ),
  check: <path d="m5 12.5 4.5 4.5L19 7" />,
  clock: (
    <>
      <circle cx="12" cy="12" r="8.5" />
      <path d="M12 7.5V12l3 2" />
    </>
  ),
  pin: (
    <>
      <path d="M12 21s6.5-5.8 6.5-11A6.5 6.5 0 0 0 5.5 10c0 5.2 6.5 11 6.5 11z" />
      <circle cx="12" cy="10" r="2.3" />
    </>
  ),
  download: (
    <>
      <path d="M12 4v11M8 11.5l4 4 4-4" />
      <path d="M4 19.5h16" />
    </>
  ),
  bold: <path d="M7 5h6a4 4 0 0 1 0 8H7zM7 13h7a4 4 0 0 1 0 8H7z" />,
  italic: <path d="M15 5h-5M14 19H9M13.5 5l-3 14" />,
  underline: <path d="M7 4v7a5 5 0 0 0 10 0V4M5 21h14" />,
  bullets: (
    <>
      <path d="M9 6h11M9 12h11M9 18h11" />
      <circle cx="4.5" cy="6" r="1" fill="currentColor" />
      <circle cx="4.5" cy="12" r="1" fill="currentColor" />
      <circle cx="4.5" cy="18" r="1" fill="currentColor" />
    </>
  ),
  numbered: <path d="M9 6h11M9 12h11M9 18h11M4 5h2v4M3.5 13.5c0-1 .8-1.5 1.5-1.5s1.5.5 1.5 1.4c0 1.4-3 1.5-3 3.6h3M3.5 19h3" />,
  link: (
    <>
      <path d="M10.5 13.5a3.5 3.5 0 0 0 5 0l2.5-2.5a3.5 3.5 0 0 0-5-5L11.5 7.5" />
      <path d="M13.5 10.5a3.5 3.5 0 0 0-5 0L6 13a3.5 3.5 0 0 0 5 5l1.5-1.5" />
    </>
  ),
  table: (
    <>
      <rect x="3" y="4.5" width="18" height="15" rx="2" />
      <path d="M3 9.5h18M3 14.5h18M9 4.5v15M15 4.5v15" />
    </>
  ),
  image: (
    <>
      <rect x="3" y="4.5" width="18" height="15" rx="2" />
      <circle cx="8.5" cy="9.5" r="1.6" />
      <path d="m4 18 5-5 3.5 3.5L15 14l5 4" />
    </>
  ),
  people: (
    <>
      <circle cx="8" cy="8.5" r="3" />
      <circle cx="16.5" cy="9.5" r="2.5" />
      <path d="M2.5 19c0-3 2.4-4.8 5.5-4.8s5.5 1.8 5.5 4.8M15 14.5c3 0 6 1.5 6 4.5" />
    </>
  ),
  shield: (
    <>
      <path d="M12 3.5 19 6v6c0 4-3 7-7 8.5C8 19 5 16 5 12V6l7-2.5z" />
      <path d="m9 12 2 2 4-4" />
    </>
  ),
  bolt: <path d="M13.5 2.5 5 13.5h5.5L9.5 21.5 19 10h-6l.5-7.5z" />,
  template: (
    <>
      <rect x="3" y="4" width="18" height="16" rx="2" />
      <path d="M7 9h10M7 13h10M7 17h6" />
    </>
  ),
  junk: (
    <>
      <path d="M12 3.5 19 6v6c0 4-3 7-7 8.5C8 19 5 16 5 12V6l7-2.5z" />
      <path d="m9.5 10.5 5 5M14.5 10.5l-5 5" />
    </>
  ),
  phishing: (
    <>
      <path d="M12 3.5 19 6v6c0 4-3 7-7 8.5C8 19 5 16 5 12V6l7-2.5z" />
      <path d="M12 8.5v4" />
      <circle cx="12" cy="15.4" r="0.7" fill="currentColor" />
    </>
  ),
  tag: (
    <>
      <path d="M20.5 13.3 12.9 20.9a2 2 0 0 1-2.8 0l-6.9-6.9a2 2 0 0 1-.6-1.4V5a1.5 1.5 0 0 1 1.5-1.5h7.6a2 2 0 0 1 1.4.6l7.4 7.4a1.5 1.5 0 0 1 0 1.8z" />
      <circle cx="8" cy="8" r="1.2" />
    </>
  ),
  signout: (
    <>
      <path d="M14 4.5H6.5A1.5 1.5 0 0 0 5 6v12a1.5 1.5 0 0 0 1.5 1.5H14" />
      <path d="M17 8.5 20.5 12 17 15.5M10 12h10" />
    </>
  ),
  save: (
    <>
      <path d="M5 4.5h11L20 8.5v11a1.5 1.5 0 0 1-1.5 1.5h-13A1.5 1.5 0 0 1 4 19.5v-13A1.5 1.5 0 0 1 5.5 4.5z" />
      <path d="M8 4.5V10h7V4.5M8 21v-6h8v6" />
    </>
  ),
  pencil: (
    <>
      <path d="M4 20h4L18.5 9.5a2.1 2.1 0 0 0-3-3L5 17v3z" />
      <path d="m13.5 6.5 4 4" />
    </>
  ),
  smile: (
    <>
      <circle cx="12" cy="12" r="8.5" />
      <path d="M8.4 14.2a4.3 4.3 0 0 0 7.2 0" />
      <path d="M9.3 9.7v.8M14.7 9.7v.8" />
    </>
  ),
  eye: (
    <>
      <path d="M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12z" />
      <circle cx="12" cy="12" r="3" />
    </>
  ),
  sun: (
    <>
      <circle cx="12" cy="12" r="4" />
      <path d="M12 2.5v2M12 19.5v2M2.5 12h2M19.5 12h2M5.4 5.4l1.4 1.4M17.2 17.2l1.4 1.4M18.6 5.4l-1.4 1.4M6.8 17.2l-1.4 1.4" />
    </>
  ),
  moon: <path d="M20 14.5A8 8 0 0 1 9.5 4 8 8 0 1 0 20 14.5z" />,
  print: (
    <>
      <path d="M7 9V4.5h10V9" />
      <path d="M7 17H5.5A1.5 1.5 0 0 1 4 15.5V11a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2v4.5a1.5 1.5 0 0 1-1.5 1.5H17" />
      <path d="M7 13.5h10v6H7z" />
    </>
  )
}

export function Icon({
  name,
  size = 18,
  className,
  strokeWidth = 1.7
}: {
  name: IconName
  size?: number
  className?: string
  strokeWidth?: number
}) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={strokeWidth}
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      aria-hidden="true"
      focusable="false"
    >
      {paths[name]}
    </svg>
  )
}
