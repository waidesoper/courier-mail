import type { MessageDetail } from '@shared/types'
import {
  displayName,
  formatBytes,
  formatFullDate,
  formatRecipientField,
  sanitizeEmailHtml
} from './utils'

/**
 * A message as a real PDF file, written here rather than through the browser's print dialog: Chrome
 * extensions cannot drive print-to-PDF without the debugger permission, and a dialog is exactly what
 * a Save as PDF button is meant to avoid.
 *
 * The document is laid out from the message itself — subject and envelope at the top, then the body
 * as text. Formatting inside the body is not reproduced (embedding pictures and CSS would need an
 * HTML engine); inline pictures are named in brackets so nothing goes unmentioned.
 */

/** A4 at 72 dpi, the paper the print sheet uses too. */
const PAGE_WIDTH = 595.28
const PAGE_HEIGHT = 841.89
const MARGIN = 56
const CONTENT_WIDTH = PAGE_WIDTH - MARGIN * 2
/** Space kept clear at the foot of every page for the footer. */
const FOOTER_ZONE = 28

const TITLE_SIZE = 15
const META_SIZE = 9
const BODY_SIZE = 10.5
const FONT_STACK = 'Helvetica, Arial, sans-serif'

/** A run of text the layout wraps; a rule is one horizontal line. */
type Block =
  | { text: string; size: number; bold: boolean; gap: number; grey?: boolean }
  | { rule: true; gap: number }

type Placed = {
  x: number
  y: number
  size: number
  bold: boolean
  grey: boolean
  text: string
  rule?: boolean
}

let metrics: CanvasRenderingContext2D | null = null

/**
 * Text width in points. The page draws with the standard Helvetica faces, so the browser measures
 * the same text with Helvetica/Arial metrics through the canvas.
 */
function measure(text: string, size: number, bold: boolean): number {
  if (!metrics) metrics = document.createElement('canvas').getContext('2d')
  if (!metrics) return text.length * size * 0.52
  metrics.font = `${bold ? 'bold ' : ''}${size}px ${FONT_STACK}`
  return metrics.measureText(text).width
}

function wrapText(text: string, size: number, bold: boolean, width = CONTENT_WIDTH): string[] {
  const words = text.split(/\s+/).filter(Boolean)
  const lines: string[] = []
  let line = ''
  const flush = () => {
    if (!line) return
    lines.push(line)
    line = ''
  }
  for (const word of words) {
    const candidate = line ? `${line} ${word}` : word
    if (measure(candidate, size, bold) <= width) {
      line = candidate
      continue
    }
    flush()
    if (measure(word, size, bold) <= width) {
      line = word
      continue
    }
    // A URL or another long token would run past the margin, so break it where it stops fitting.
    let rest = word
    while (measure(rest, size, bold) > width && rest.length > 1) {
      let cut = rest.length
      while (cut > 1 && measure(rest.slice(0, cut), size, bold) > width) cut -= 1
      lines.push(rest.slice(0, cut))
      rest = rest.slice(cut)
    }
    line = rest
  }
  flush()
  return lines.length ? lines : ['']
}

/** The message body as plain text: block boundaries and <br> become line breaks. */
function bodyText(html: string): string {
  if (!html.trim()) return ''
  const holder = document.createElement('div')
  // Off to the side but rendered, so innerText reports line breaks rather than raw markup.
  holder.style.cssText = 'position: fixed; top: 0; left: -10000px; width: 760px;'
  holder.innerHTML = sanitizeEmailHtml(html)
  for (const image of holder.querySelectorAll('img')) {
    const label = image.getAttribute('alt')?.trim() || 'image'
    image.replaceWith(document.createTextNode(` [${label}] `))
  }
  document.body.appendChild(holder)
  const text = holder.innerText
  holder.remove()
  return text.replace(/\u00a0/g, ' ')
}

function buildBlocks(message: MessageDetail): Block[] {
  const blocks: Block[] = []
  const title = message.subject.trim() || '(no subject)'
  wrapText(title, TITLE_SIZE, true).forEach((line, index) => {
    blocks.push({ text: line, size: TITLE_SIZE, bold: true, gap: index === 0 ? 0 : 2 })
  })

  const meta = (text: string, gap = 4) => blocks.push({ text, size: META_SIZE, bold: false, gap, grey: true })
  meta(`From: ${displayName(message.from)} <${message.from.address}>`, 10)
  meta(`To: ${formatRecipientField(message.toRecipients) || 'you'}`)
  if (message.ccRecipients.length) meta(`Cc: ${formatRecipientField(message.ccRecipients)}`)
  meta(`Date: ${formatFullDate(message.receivedDateTime)}`)
  const attachments = message.attachments.filter((item) => !item.isInline)
  if (attachments.length) {
    meta(`Attachments: ${attachments.map((item) => `${item.name} (${formatBytes(item.size)})`).join(', ')}`)
  }

  blocks.push({ rule: true, gap: 12 })

  let blank = false
  for (const raw of bodyText(message.bodyHtml).split('\n')) {
    const line = raw.trim()
    if (!line) {
      blank = true
      continue
    }
    wrapText(line, BODY_SIZE, false).forEach((part, index) => {
      blocks.push({ text: part, size: BODY_SIZE, bold: false, gap: index === 0 && blank ? 8 : 0 })
    })
    blank = false
  }
  return blocks
}

/** Fills A4 pages top to bottom, starting a new one whenever a line would cross the footer. */
function layout(blocks: Block[]): Placed[][] {
  const pages: Placed[][] = [[]]
  let y = PAGE_HEIGHT - MARGIN
  const page = (): Placed[] => pages[pages.length - 1]!
  const fits = (height: number): boolean => y - height >= MARGIN + FOOTER_ZONE
  const nextPage = () => {
    pages.push([])
    y = PAGE_HEIGHT - MARGIN
  }

  for (const block of blocks) {
    if ('rule' in block) {
      if (!fits(block.gap + 10)) nextPage()
      y -= block.gap
      page().push({ x: MARGIN, y, size: 0, bold: false, grey: true, text: '', rule: true })
      y -= 8
      continue
    }
    const step = block.size * 1.42
    wrapText(block.text, block.size, block.bold).forEach((text, index) => {
      const gap = index === 0 ? block.gap : 0
      if (!fits(gap + step)) nextPage()
      y -= gap + block.size
      page().push({ x: MARGIN, y, size: block.size, bold: block.bold, grey: Boolean(block.grey), text })
      y -= step - block.size
    })
  }
  return pages
}

/**
 * WinAnsi differs from Latin-1 only in 0x80–0x9F, where the typographic characters a mail body is
 * full of live; everything else falls back to the Latin-1 byte or a question mark.
 */
const WIN_ANSI_EXTRA: Record<string, number> = {
  '€': 0x80,
  '‚': 0x82,
  'ƒ': 0x83,
  '„': 0x84,
  '…': 0x85,
  '†': 0x86,
  '‡': 0x87,
  'ˆ': 0x88,
  '‰': 0x89,
  'Š': 0x8a,
  '‹': 0x8b,
  'Œ': 0x8c,
  'Ž': 0x8e,
  '‘': 0x91,
  '’': 0x92,
  '“': 0x93,
  '”': 0x94,
  '•': 0x95,
  '–': 0x96,
  '—': 0x97,
  '˜': 0x98,
  '™': 0x99,
  'š': 0x9a,
  '›': 0x9b,
  'œ': 0x9c,
  'ž': 0x9e,
  'Ÿ': 0x9f
}

function encode(text: string): string {
  let out = ''
  for (const char of text) {
    const mapped = WIN_ANSI_EXTRA[char]
    if (mapped !== undefined) {
      out += String.fromCharCode(mapped)
      continue
    }
    const code = char.codePointAt(0) ?? 0x3f
    if (code >= 0x20 && code <= 0x7e) out += char
    else if (code >= 0xa0 && code <= 0xff) out += String.fromCharCode(code)
    else out += '?'
  }
  return out
}

/** A PDF literal string: WinAnsi bytes with the three syntax characters escaped. */
function pdfString(text: string): string {
  return `(${encode(text).replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)')})`
}

function contentStream(page: Placed[], number: number, total: number, subject: string): string {
  const parts: string[] = []
  for (const item of page) {
    if (item.rule) {
      parts.push(
        `0.82 G 0.6 w ${item.x.toFixed(2)} ${item.y.toFixed(2)} m ${(item.x + CONTENT_WIDTH).toFixed(2)} ${item.y.toFixed(2)} l S`
      )
      continue
    }
    const font = item.bold ? 'F2' : 'F1'
    const colour = item.grey ? '0.38 g' : '0 g'
    parts.push(
      `BT /${font} ${item.size} Tf ${colour} 1 0 0 1 ${item.x.toFixed(2)} ${item.y.toFixed(2)} Tm ${pdfString(item.text)} Tj ET`
    )
  }
  const footer = `${subject}  ·  page ${number} of ${total}`
  parts.push(
    `BT /F1 8 Tf 0.45 g 1 0 0 1 ${MARGIN} ${MARGIN - 18} Tm ${pdfString(footer)} Tj ET`
  )
  return parts.join('\n')
}

/** Assembles the pages into a PDF 1.4 file: catalog, page tree, two standard fonts, xref. */
function pdfBytes(pages: Placed[][], subject: string): Uint8Array<ArrayBuffer> {
  const objects: string[] = []
  // 1 catalog and 2 page tree are written last, once the page ids are known.
  objects.push('')
  objects.push('')
  objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>')
  objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>')

  const kids: number[] = []
  pages.forEach((page, index) => {
    const stream = contentStream(page, index + 1, pages.length, subject)
    const contentId = objects.length + 1
    objects.push(`<< /Length ${stream.length} >>\nstream\n${stream}\nendstream`)
    const pageId = objects.length + 1
    objects.push(
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${PAGE_WIDTH} ${PAGE_HEIGHT}] ` +
        `/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${contentId} 0 R >>`
    )
    kids.push(pageId)
  })

  objects[1] = `<< /Type /Pages /Kids [${kids.map((id) => `${id} 0 R`).join(' ')}] /Count ${pages.length} >>`
  objects[0] = '<< /Type /Catalog /Pages 2 0 R >>'

  // Every character written so far is a single byte, so string length is the file offset.
  let body = `%PDF-1.4\n%${String.fromCharCode(0xe2, 0xe3, 0xcf, 0xd3)}\n`
  const offsets: number[] = []
  objects.forEach((object, index) => {
    offsets.push(body.length)
    body += `${index + 1} 0 obj\n${object}\nendobj\n`
  })
  const startxref = body.length
  body += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`
  for (const offset of offsets) body += `${String(offset).padStart(10, '0')} 00000 n \n`
  body += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${startxref}\n%%EOF\n`

  const bytes = new Uint8Array(new ArrayBuffer(body.length))
  for (let index = 0; index < body.length; index += 1) bytes[index] = body.charCodeAt(index) & 0xff
  return bytes
}

export function messagePdf(message: MessageDetail): Blob {
  const pages = layout(buildBlocks(message))
  return new Blob([pdfBytes(pages, message.subject.trim() || 'Message')], { type: 'application/pdf' })
}

/** `Quarterly report 2026-11-30.pdf`, with the characters a file name cannot hold removed. */
export function pdfFileName(message: MessageDetail): string {
  const subject =
    message.subject
      .replace(/[\\/:*?"<>|]/g, ' ')
      .replace(/[\u0000-\u001f]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 70) || 'Message'
  return `${subject} ${message.receivedDateTime.slice(0, 10)}.pdf`
}
