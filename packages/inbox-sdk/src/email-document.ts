import { DomUtils, parseDocument } from 'htmlparser2'
import type { Message } from './contracts'

const FONT_SIZE = { Small: 14, Medium: 15, Large: 17 }

function element(html: string) {
  return parseDocument(html).children.find(DomUtils.isTag)!
}

/** Shape a document already sanitized by the SDK. Serve with a scriptless CSP. */
export function renderEmailDocument(
  message: Pick<Message, 'bodyDocument' | 'bodyHtml' | 'bodyFormat'>,
  options: { fontSize?: keyof typeof FONT_SIZE } = {},
): { html: string; blockedImages: number } {
  const rich = message.bodyFormat === 'text' ? undefined : message.bodyDocument
  const document = parseDocument(rich?.html ?? message.bodyHtml)
  const root = document.children.filter(DomUtils.isTag).find(node => node.name === 'html')
  const html = root ?? element('<html></html>')
  const siblings = document.children.flatMap(node => node === root ? root.children : [node])
  const body = siblings.filter(DomUtils.isTag).find(node => node.name === 'body') ?? element('<body></body>')
  const content = siblings.flatMap(node => node === body ? body.children : [node])
  for (const node of content) if (node.type !== 'directive') DomUtils.appendChild(body, node)
  if (body.parent !== html) DomUtils.appendChild(html, body)

  const size = FONT_SIZE[options.fontSize ?? 'Medium']
  const styles = rich?.styles.replace(/<\/style/gi, '<\\/style') ?? ''
  const head = element(`<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <meta name="referrer" content="no-referrer">
    <style>
      :where(html) { color-scheme: light; color: #222; background: #fff; font: ${size}px/1.6 "Helvetica Neue", sans-serif; }
      :where(body) { margin: 16px; overflow-wrap: anywhere; }
      :where(img, table) { max-width: 100%; }
      :where(img) { height: auto; }
      :where(pre) { white-space: pre-wrap; }
      :where(a) { color: #3859a7; }
      details[data-inbox-disclosure] > summary { width: fit-content; padding: 10px 0; cursor: pointer; }
      details[data-inbox-disclosure]:not([open]) > summary > span:last-child,
      details[data-inbox-disclosure][open] > summary > span:first-child { display: none; }
    </style>
    <style>${styles}</style>
  </head>`)
  DomUtils.prependChild(html, head)

  const isQuote = (node: typeof html.children[number]) => DomUtils.isTag(node) && node.attribs['data-inbox-quoted-history'] === 'true'
  const inDisclosure = (node: typeof html.children[number]) => {
    for (let parent = node.parent; parent; parent = parent.parent) {
      if (DomUtils.isTag(parent) && parent.name === 'details' && 'data-inbox-disclosure' in parent.attribs) return true
    }
    return false
  }
  for (const first of DomUtils.findAll(isQuote, html.children)) {
    if (inDisclosure(first)) continue
    const disclosure = element('<details data-inbox-disclosure><summary><span>Show quoted text</span><span>Hide quoted text</span></summary></details>')
    DomUtils.prepend(first, disclosure)
    for (let node: typeof first.next = first; node && (isQuote(node) || node.type === 'comment' || node.type === 'text' && !node.data.trim());) {
      const next: typeof first.next = node.next
      DomUtils.appendChild(disclosure, node)
      node = next
    }
  }

  let blockedImages = 0
  for (const image of DomUtils.findAll(node => node.name === 'img', html.children)) {
    const attributes = image.attribs
    if (attributes['data-inbox-tracking'] === 'true') {
      DomUtils.removeElement(image)
    } else if (/^cid:/i.test(attributes.src ?? '')) {
      DomUtils.replaceElement(image, element('<span role="img" aria-label="Inline image unavailable" data-inbox-image-error>Inline image unavailable</span>'))
    } else if ('data-openmail-src' in attributes && !('src' in attributes)) {
      const pixel = Number(attributes.width) === 1 && Number(attributes.height) === 1
      const hidden = /(?:^|;)\s*(?:display\s*:\s*none|visibility\s*:\s*hidden|opacity\s*:\s*0(?:\.0+)?)\s*(?:!important\s*)?(?:;|$)/i.test(attributes.style ?? '')
      if (pixel || hidden) {
        DomUtils.removeElement(image)
      } else {
        if (attributes.alt !== '') blockedImages++
        attributes.style = `${attributes.style ?? ''};opacity:0!important`
      }
    }
  }
  return { html: `<!doctype html>${DomUtils.getOuterHTML(html, { encodeEntities: 'utf8' })}`, blockedImages }
}
