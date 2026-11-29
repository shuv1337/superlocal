import { createHmac, randomBytes, timingSafeEqual } from 'node:crypto'
import { setTimeout as wait } from 'node:timers/promises'
import {
  attachmentContent,
  attachmentUrl,
  buildThreads,
  clampLimit,
  createMailAccount,
  encodeBase64Url,
  decodeBase64Url,
  htmlToPlainText,
  normalizeCursor,
  normalizeDate,
  parseParticipant,
  parseParticipants,
  previewText,
  providerBytes,
  providerJson,
  providerRequest,
  ProviderAuthorizationError,
  ProviderCursorExpiredError,
  ProviderError,
  ProviderMutationError,
  ProviderNotFoundError,
  ProviderRateLimitError,
  ProviderSendNotDispatchedError,
  requireThread,
  UnsupportedOperationError,
  type Attachment,
  type AttachmentData,
  type InboxProvider,
  type KnownMessageState,
  type ListOptions,
  type MailAccount,
  type MailFolder,
  type MailMessage,
  type MailThread,
  type MessageMutation,
  type Participant,
  type ProviderCapabilities,
  type ProviderCredentials,
  type ProviderFolder,
  type ProviderListResult,
  type SendContext,
  type SendInput,
  type SendResult,
  type SyncCursor,
  type SyncContext,
  type SyncOptions,
  type SyncResult,
} from './types'

export interface OutlookCredentials extends ProviderCredentials {
  accessToken: string
}

interface GraphRecipient {
  emailAddress?: { name?: string; address?: string }
}

interface GraphAttachment {
  id: string
  name?: string
  contentType?: string
  size?: number
  isInline?: boolean
  contentId?: string
}

interface GraphMessage {
  id: string
  conversationId?: string
  internetMessageId?: string
  parentFolderId?: string
  from?: GraphRecipient
  sender?: GraphRecipient
  toRecipients?: GraphRecipient[]
  ccRecipients?: GraphRecipient[]
  bccRecipients?: GraphRecipient[]
  replyTo?: GraphRecipient[]
  internetMessageHeaders?: Array<{ name: string; value: string }>
  subject?: string
  bodyPreview?: string
  body?: { contentType?: string; content?: string }
  receivedDateTime?: string
  sentDateTime?: string
  createdDateTime?: string
  isRead?: boolean
  isDraft?: boolean
  hasAttachments?: boolean
  attachments?: GraphAttachment[]
  categories?: string[]
  flag?: { flagStatus?: 'notFlagged' | 'complete' | 'flagged' }
  '@removed'?: { reason?: string }
}

interface GraphCollection<T> {
  value: T[]
  '@odata.nextLink'?: string
  '@odata.deltaLink'?: string
  '@odata.count'?: number
}

interface GraphFolder {
  id: string
  displayName: string
  unreadItemCount?: number
  totalItemCount?: number
}

const MESSAGE_FIELDS = [
  'id',
  'conversationId',
  'internetMessageId',
  'parentFolderId',
  'from',
  'sender',
  'toRecipients',
  'ccRecipients',
  'bccRecipients',
  'replyTo',
  'internetMessageHeaders',
  'subject',
  'bodyPreview',
  'body',
  'receivedDateTime',
  'sentDateTime',
  'createdDateTime',
  'isRead',
  'isDraft',
  'hasAttachments',
  'categories',
  'flag',
].join(',')

// contentId exists only on fileAttachment; selecting it on the base attachment type is a Graph 400.
const ATTACHMENT_FIELDS = 'id,name,contentType,size,isInline,microsoft.graph.fileAttachment/contentId'

/**
 * Exchange Online throttles an application at four concurrent requests per mailbox
 * (ApplicationThrottled, HTTP 429). One provider instance serves one mailbox, so every
 * Graph call shares this budget, with one slot of headroom for requests still settling upstream.
 */
const MAX_CONCURRENT_REQUESTS = 3
const MAX_ATTEMPTS = 3
const MAX_INLINE_WAIT_MS = 5_000
const SYNC_DEADLINE_MS = 20_000
const STATE_FIELDS = new Set(['id', 'isRead', 'flag', 'categories', 'parentFolderId', 'isDraft'])

type RequestPolicy =
  | { mode: 'foreground' }
  | { mode: 'continuation'; onDispatch?: () => void }
  | { mode: 'sync' | 'sync-page'; deadline: number; signal: AbortSignal }

type DeltaItem = { message: GraphMessage; fetchDetails: boolean; folder: MailFolder }

function isCompleteGraphMessage(message: GraphMessage): boolean {
  return typeof message.receivedDateTime === 'string' && Number.isFinite(Date.parse(message.receivedDateTime))
    && typeof message.body?.content === 'string' && typeof message.subject === 'string'
    && (typeof (message.from ?? message.sender)?.emailAddress?.address === 'string' || message.isDraft === true)
}

function stateFieldsOnly(message: GraphMessage): boolean {
  return Object.keys(message).every(key => STATE_FIELDS.has(key) || key.startsWith('@odata.'))
}

function validateGraphFlags(message: GraphMessage): void {
  if ('isRead' in message && typeof message.isRead !== 'boolean'
    || 'flag' in message && !['flagged', 'notFlagged', 'complete'].includes(message.flag?.flagStatus ?? '')) {
    throw new ProviderError('outlook', 'UPSTREAM', 'Graph returned invalid message flags')
  }
}

function hasInlineAttachments(message: GraphMessage): boolean {
  return typeof message.body?.contentType === 'string' && message.body.contentType.toLowerCase() === 'html'
    && typeof message.body.content === 'string' && /\bcid\s*:/i.test(message.body.content)
}

function matchesKnownContent(message: GraphMessage, known: KnownMessageState): boolean {
  if (message.subject !== known.subject || normalizeDate(message.receivedDateTime) !== known.receivedAt) return false
  if (Array.isArray(message.attachments)) return false
  // A CID reference can resolve to no attachments even after a successful lookup.
  if (known.hasAttachments !== undefined && known.hasAttachments !== Boolean(message.hasAttachments)
    && !(known.hasAttachments && hasInlineAttachments(message))) return false
  if (!known.body) return false
  if (message.replyTo !== undefined
    && JSON.stringify(graphRecipients(message.replyTo)) !== JSON.stringify(known.body.replyTo ?? [])) return false
  const html = typeof message.body?.contentType === 'string' && message.body.contentType.toLowerCase() === 'html'
  const cached = html ? known.body.bodyHtml : known.body.bodyText
  return typeof cached === 'string' && message.body?.content === cached && (html || known.body.bodyHtml === '')
}

const GRAPH_FOLDERS: Partial<Record<MailFolder, string>> = {
  inbox: 'inbox',
  sent: 'sentitems',
  drafts: 'drafts',
  archive: 'archive',
  trash: 'deleteditems',
  spam: 'junkemail',
}

const OUTLOOK_CAPABILITIES: Readonly<ProviderCapabilities> = Object.freeze({
  sync: true,
  incrementalSync: true,
  deltaSync: true,
  send: true,
  reply: true,
  threads: true,
  folders: true,
  createFolders: true,
  labels: true,
  archive: true,
  trash: true,
  permanentDelete: false,
  markRead: true,
  markUnread: true,
  star: true,
  attachments: true,
  search: true,
})

function graphParticipant(recipient: GraphRecipient | undefined): Participant {
  const address = recipient?.emailAddress
  const email = typeof address?.address === 'string' ? address.address : ''
  return parseParticipant({ name: typeof address?.name === 'string' ? address.name : email, email })
}

function graphRecipients(values: GraphRecipient[] | undefined): Participant[] {
  return (Array.isArray(values) ? values : []).map(graphParticipant).filter((participant) => participant.email)
}

function recipientPayload(values: SendInput['to'] | SendInput['cc']): GraphRecipient[] {
  return parseParticipants(values).map((participant) => ({
    emailAddress: { address: participant.email, ...(participant.name ? { name: participant.name } : {}) },
  }))
}

function classifyFolder(name: string): MailFolder | null {
  const normalized = name.toLowerCase().replace(/[\s_-]/g, '')
  if (normalized === 'inbox') return 'inbox'
  if (normalized === 'sentitems' || normalized === 'sent') return 'sent'
  if (normalized === 'drafts') return 'drafts'
  if (normalized === 'archive') return 'archive'
  if (normalized === 'deleteditems' || normalized === 'trash' || normalized === 'deleted') return 'trash'
  if (normalized === 'junkemail' || normalized === 'junk' || normalized === 'spam') return 'spam'
  return null
}

export class OutlookProvider implements InboxProvider {
  readonly type = 'outlook' as const
  readonly capabilities = OUTLOOK_CAPABILITIES
  readonly reportsSendDispatch = true
  readonly accountId: string
  private readonly credentials: OutlookCredentials
  private readonly baseUrl: string
  private readonly fetcher: typeof globalThis.fetch
  private readonly folderIds = new Map<string, MailFolder>()
  private readonly requests = new AbortController()
  private activeRequests = 0
  private blockedUntil = 0
  private readonly queuedRequests: Array<() => void> = []
  // Preview continuations are instance-bound, like Inbound snapshots; durable sync uses its separate cursor.
  private readonly cursorKey = randomBytes(32)

  constructor(credentials: OutlookCredentials) {
    if (!credentials.accountId || !credentials.accessToken) {
      throw new ProviderError('outlook', 'VALIDATION', 'Outlook requires an account ID and OAuth access token')
    }
    this.credentials = { ...credentials }
    this.accountId = credentials.accountId
    this.baseUrl = (credentials.baseUrl ?? 'https://graph.microsoft.com/v1.0').replace(/\/$/, '')
    this.fetcher = credentials.fetch ?? globalThis.fetch
  }

  private resolveUrl(pathOrUrl: string): string {
    if (pathOrUrl.startsWith('/')) return `${this.baseUrl}${pathOrUrl}`
    let target: URL
    try {
      target = new URL(pathOrUrl)
    } catch {
      throw new ProviderCursorExpiredError('outlook', 'Graph pagination cursor is not a valid API URL')
    }
    const base = new URL(this.baseUrl)
    if (target.origin !== base.origin || !target.pathname.startsWith(`${base.pathname.replace(/\/$/, '')}/`)) {
      throw new ProviderCursorExpiredError('outlook', 'Graph pagination cursor points outside the configured API')
    }
    return target.toString()
  }

  private headers(init: RequestInit = {}, pageSize?: number): Headers {
    const headers = new Headers(init.headers)
    headers.set('Authorization', `Bearer ${this.credentials.accessToken}`)
    headers.set('Accept', 'application/json')
    if (init.body && !headers.has('Content-Type')) headers.set('Content-Type', 'application/json')

    // Immutable identifiers must be requested on every Graph call, including delta pages and moves.
    const preferences = ['IdType="ImmutableId"']
    if (pageSize) preferences.push(`odata.maxpagesize=${pageSize}`)
    const existing = headers.get('Prefer')
    if (existing) preferences.push(existing)
    headers.set('Prefer', preferences.join(', '))
    return headers
  }

  private async slot(signal: AbortSignal): Promise<void> {
    signal.throwIfAborted()
    if (this.activeRequests < MAX_CONCURRENT_REQUESTS) {
      this.activeRequests++
      return
    }
    await new Promise<void>((resolve, reject) => {
      const resume = () => { signal.removeEventListener('abort', abort); resolve() }
      const abort = () => {
        this.queuedRequests.splice(this.queuedRequests.indexOf(resume), 1)
        reject(signal.reason)
      }
      this.queuedRequests.push(resume)
      signal.addEventListener('abort', abort, { once: true })
    })
  }

  private rateLimit(cause?: ProviderError): ProviderRateLimitError {
    return new ProviderRateLimitError('outlook', cause?.message, {
      retryAfter: Math.max(1, Math.ceil((this.blockedUntil - Date.now()) / 1000)),
      status: cause?.status, kind: cause?.kind, details: cause?.details,
    })
  }

  /** Check the cooldown again after acquiring a slot: another request may have just been throttled. */
  private async limited<T>(run: (signal: AbortSignal) => Promise<T>, policy: RequestPolicy, callSignal?: AbortSignal | null): Promise<T> {
    const signals = [this.requests.signal]
    if (callSignal) signals.push(callSignal)
    if ('signal' in policy) signals.push(policy.signal)
    const signal = AbortSignal.any(signals)
    const inlineUntil = Math.min(Date.now() + MAX_INLINE_WAIT_MS, policy.mode === 'sync' ? policy.deadline : Infinity)
    let attempts = 0
    let throttle: ProviderRateLimitError | undefined
    try {
      while (true) {
        signal.throwIfAborted()
        const delay = this.blockedUntil - Date.now()
        if (delay > 0) {
          if (policy.mode === 'foreground' || policy.mode === 'sync-page' || this.blockedUntil >= inlineUntil) throw throttle ?? this.rateLimit()
          await wait(delay, undefined, { signal })
        }
        await this.slot(signal)
        try {
          signal.throwIfAborted()
          if (Date.now() < this.blockedUntil) continue
          attempts++
          const result = await run(signal)
          signal.throwIfAborted()
          return result
        } catch (error) {
          if (!(error instanceof ProviderError) || !(error.status === 429 || error.status === 503 && error.retryAfter !== undefined)) throw error
          const delay = error.retryAfter === undefined ? Math.min(5_000, 1000 * 2 ** (attempts - 1)) : error.retryAfter * 1000
          this.blockedUntil = Math.max(this.blockedUntil, Date.now() + Math.ceil(delay * (1 + Math.random() * 0.2)))
          throttle = this.rateLimit(error)
          if (policy.mode !== 'sync' || attempts >= MAX_ATTEMPTS) throw throttle
        } finally {
          const next = this.queuedRequests.shift()
          if (next) next()
          else this.activeRequests--
        }
      }
    } catch (error) {
      if (signal.aborted) {
        if ('signal' in policy && policy.signal.aborted && !this.requests.signal.aborted) throw this.rateLimit()
        throw new ProviderError('outlook', 'NETWORK', 'Graph request was interrupted', { retryable: true, cause: error })
      }
      throw error
    }
  }

  private request<T>(pathOrUrl: string, init: RequestInit = {}, pageSize?: number, policy: RequestPolicy = { mode: 'foreground' }): Promise<T> {
    const url = this.resolveUrl(pathOrUrl)
    const headers = this.headers(init, pageSize)
    return this.limited(signal => {
      if (policy.mode === 'continuation') policy.onDispatch?.()
      return providerJson<T>('outlook', this.fetcher, url, { ...init, headers, signal }, this.credentials.timeoutMs)
    }, policy, init.signal)
  }

  private async collection<T extends { id: string }>(
    pathOrUrl: string,
    init: RequestInit = {},
    pageSize?: number,
    policy?: RequestPolicy,
  ): Promise<GraphCollection<T>> {
    const result = await this.request<GraphCollection<T>>(pathOrUrl, init, pageSize, policy)
    if (!result || typeof result !== 'object' || !Array.isArray(result.value)) {
      throw new ProviderError('outlook', 'UPSTREAM', 'Graph returned an invalid collection')
    }
    if (result.value.some((item) => !item || typeof item !== 'object' || typeof item.id !== 'string' || !item.id)) {
      throw new ProviderError('outlook', 'UPSTREAM', 'Graph returned a collection item without a valid identifier')
    }
    for (const key of ['@odata.nextLink', '@odata.deltaLink'] as const) {
      const link = result[key]
      if (link !== undefined && (typeof link !== 'string' || !link)) {
        throw new ProviderCursorExpiredError('outlook', 'Graph returned an invalid pagination cursor')
      }
      if (link) this.resolveUrl(link)
    }
    return result
  }

  private normalizeAttachment(attachment: GraphAttachment, messageId: string): Attachment {
    if (!attachment || typeof attachment.id !== 'string' || !attachment.id) {
      throw new ProviderError('outlook', 'UPSTREAM', 'Graph returned an attachment without a valid identifier')
    }
    return {
      id: attachment.id,
      filename: typeof attachment.name === 'string' && attachment.name ? attachment.name : 'attachment',
      contentType: typeof attachment.contentType === 'string' && attachment.contentType
        ? attachment.contentType
        : 'application/octet-stream',
      size: typeof attachment.size === 'number' && Number.isFinite(attachment.size) && attachment.size >= 0
        ? attachment.size
        : 0,
      url: attachmentUrl(this.accountId, messageId, attachment.id),
      ...(attachment.isInline ? { inline: true } : {}),
      ...(typeof attachment.contentId === 'string' && attachment.contentId ? { contentId: attachment.contentId } : {}),
    }
  }

  private normalize(message: GraphMessage, folderHint?: MailFolder): MailMessage {
    if (!message || typeof message.id !== 'string' || !message.id) {
      throw new ProviderError('outlook', 'UPSTREAM', 'Graph returned a message without a valid identifier')
    }
    validateGraphFlags(message)
    const body = typeof message.body?.content === 'string' ? message.body.content : ''
    const isHtml = typeof message.body?.contentType === 'string' && message.body.contentType.toLowerCase() === 'html'
    const folder = message.isDraft
      ? 'drafts'
      : message.parentFolderId
        ? this.folderIds.get(message.parentFolderId) ?? folderHint ?? 'inbox'
        : folderHint ?? 'inbox'
    return {
      id: message.id,
      threadId: typeof message.conversationId === 'string' && message.conversationId ? message.conversationId : message.id,
      accountId: this.accountId,
      from: graphParticipant(message.from ?? message.sender),
      to: graphRecipients(message.toRecipients),
      cc: graphRecipients(message.ccRecipients),
      bcc: graphRecipients(message.bccRecipients),
      replyTo: graphRecipients(message.replyTo),
      ...(message.internetMessageId ? { rfcMessageId: message.internetMessageId } : {}),
      headers: Object.fromEntries((message.internetMessageHeaders ?? []).map(({ name, value }) => [name.toLowerCase(), value])),
      ...(message.internetMessageHeaders?.find((header) => header.name.toLowerCase() === 'in-reply-to')?.value
        ? { inReplyTo: message.internetMessageHeaders.find((header) => header.name.toLowerCase() === 'in-reply-to')!.value } : {}),
      references: message.internetMessageHeaders?.find((header) => header.name.toLowerCase() === 'references')?.value.match(/<[^>]+>/g) ?? [],
      subject: typeof message.subject === 'string' ? message.subject : '',
      preview: typeof message.bodyPreview === 'string' ? message.bodyPreview : previewText(body),
      bodyText: isHtml ? htmlToPlainText(body) : body,
      bodyHtml: isHtml ? body : '',
      receivedAt: normalizeDate(message.receivedDateTime ?? message.sentDateTime ?? message.createdDateTime),
      isRead: message.isRead ?? false,
      isStarred: message.flag?.flagStatus === 'flagged',
      folder,
      folderIds: message.parentFolderId ? [message.parentFolderId] : [folder],
      labels: Array.isArray(message.categories)
        ? message.categories.filter((category): category is string => typeof category === 'string')
        : [],
      attachments: (Array.isArray(message.attachments) ? message.attachments : [])
        .map((attachment) => this.normalizeAttachment(attachment, message.id)),
    }
  }

  private async hydrate(message: GraphMessage, folderHint?: MailFolder, policy?: RequestPolicy): Promise<MailMessage> {
    if ((message.hasAttachments || hasInlineAttachments(message)) && !Array.isArray(message.attachments)) {
      const attachments: GraphAttachment[] = []
      let path: string | undefined = `/me/messages/${encodeURIComponent(message.id)}/attachments?$select=${ATTACHMENT_FIELDS}`
      const seen = new Set<string>()
      while (path) {
        const url = this.resolveUrl(path)
        if (seen.has(url)) throw new ProviderCursorExpiredError('outlook', 'Graph attachment pagination cursor repeated')
        seen.add(url)
        const page: GraphCollection<GraphAttachment> = await this.collection<GraphAttachment>(path, {}, undefined, policy)
        attachments.push(...page.value)
        path = page['@odata.nextLink']
      }
      message = { ...message, attachments }
    }
    return this.normalize(message, folderHint)
  }

  private async hydrateMessages(
    messages: GraphMessage[],
    folderHint?: MailFolder,
    search = false,
  ): Promise<MailMessage[]> {
    const unique = [...new Map(messages.map((message) => [message.id, message])).values()]
    const hydrated: MailMessage[] = []

    for (let index = 0; index < unique.length; index += 5) {
      const settled = await Promise.allSettled(
        unique.slice(index, index + 5).map((message) =>
           search || !('receivedDateTime' in message) ? this.getMessage(message.id) : this.hydrate(message, folderHint),
        ),
      )
      for (const result of settled) {
        if (result.status === 'fulfilled') hydrated.push(result.value)
        else if (!(result.reason instanceof ProviderNotFoundError)) throw result.reason
      }
    }

    return hydrated
  }

  private async hydrateDelta(
    items: DeltaItem[],
    policy: Extract<RequestPolicy, { signal: AbortSignal }>,
  ): Promise<{ messages: MailMessage[]; hasDeferred: boolean; retryAfter: number }> {
    const hydrated: MailMessage[] = []
    let next = 0, retryAfter = 0
    let hasDeferred = false
    let fatal: { error: unknown } | undefined
    const defer = (error: ProviderError) => {
      hasDeferred = true
      retryAfter = Math.max(retryAfter, error.retryAfter || 1)
    }
    const worker = async () => {
      while (!fatal && !hasDeferred && next < items.length) {
        if (policy.signal.aborted) { defer(this.rateLimit()); break }
        const index = next++
        const { message, fetchDetails, folder } = items[index]!
        try {
          hydrated[index] = fetchDetails ? await this.messageDetails(message.id, folder, policy) : await this.hydrate(message, folder, policy)
        } catch (error) {
          if (error instanceof ProviderNotFoundError) continue
          if (error instanceof ProviderError && error.retryable && !this.requests.signal.aborted) {
            defer(error)
          } else {
            fatal = { error }
          }
        }
      }
    }
    await Promise.all(Array.from({ length: Math.min(MAX_CONCURRENT_REQUESTS, items.length) }, worker))
    if (fatal) throw fatal.error
    return { messages: hydrated.filter(Boolean), hasDeferred, retryAfter }
  }

  private folderPath(folder: MailFolder | undefined): string {
    if (!folder) return '/me/messages'
    if (folder === 'starred') return '/me/messages'
    if (folder === 'scheduled' || folder === 'snoozed') throw new UnsupportedOperationError('outlook', `the ${folder} folder`)
    const id = GRAPH_FOLDERS[folder] ?? folder
    return `/me/mailFolders/${encodeURIComponent(id)}/messages`
  }

  async getAccount(): Promise<MailAccount> {
    const [profile, inbox] = await Promise.all([
      this.request<{ displayName?: string; mail?: string; userPrincipalName?: string }>('/me?$select=displayName,mail,userPrincipalName'),
      this.request<GraphFolder>('/me/mailFolders/inbox?$select=id,displayName,unreadItemCount'),
    ])
    this.folderIds.set(inbox.id, 'inbox')
    const email = profile.mail ?? profile.userPrincipalName ?? this.credentials.email ?? ''
    return createMailAccount('outlook', this.credentials, {
      email,
      name: this.credentials.name ?? profile.displayName ?? email,
      unreadCount: inbox.unreadItemCount ?? 0,
    })
  }

  async listFolders(): Promise<ProviderFolder[]> {
    const folders: ProviderFolder[] = []
    let path: string | undefined = '/me/mailFolders?$top=100&$select=id,displayName,unreadItemCount,totalItemCount'
    const seen = new Set<string>()
    while (path) {
      const url = this.resolveUrl(path)
      if (seen.has(url)) throw new ProviderCursorExpiredError('outlook', 'Graph folder pagination cursor repeated')
      seen.add(url)
      const result: GraphCollection<GraphFolder> = await this.collection<GraphFolder>(path)
      for (const item of result.value) {
        if (typeof item.displayName !== 'string') {
          throw new ProviderError('outlook', 'UPSTREAM', 'Graph returned a folder without a valid display name')
        }
        const classified = this.folderIds.get(item.id) ?? classifyFolder(item.displayName)
        const folder = classified ?? 'inbox'
        this.folderIds.set(item.id, folder)
        folders.push({
          id: item.id,
          name: item.displayName,
          folder,
          kind: 'folder',
          ...(classified ? {} : { path: item.displayName, custom: true }),
          unreadCount: item.unreadItemCount ?? 0,
          totalCount: item.totalItemCount ?? 0,
        })
      }
      path = result['@odata.nextLink']
    }
    folders.push({ id: 'flagged', name: 'Flagged', folder: 'starred' })
    return folders
  }

  async createFolder(name: string): Promise<ProviderFolder> {
    let folder: GraphFolder
    try {
      folder = await this.request<GraphFolder>('/me/mailFolders', {
        method: 'POST',
        body: JSON.stringify({ displayName: name }),
      })
    } catch (error) {
      const details = error instanceof ProviderError && error.details && typeof error.details === 'object'
        ? error.details as { error?: { code?: string } }
        : undefined
      if (error instanceof ProviderError && ['ErrorFolderExists', 'ErrorNameAlreadyExists', 'nameAlreadyExists']
        .includes(details?.error?.code ?? '')) {
        throw new ProviderError('outlook', 'VALIDATION', 'A folder with that name already exists', {
          status: 409,
          details: error.details,
          cause: error,
        })
      }
      throw error
    }
    if (!folder || typeof folder.id !== 'string' || !folder.id || typeof folder.displayName !== 'string') {
      throw new ProviderError('outlook', 'UPSTREAM', 'Graph returned an invalid created folder')
    }
    this.folderIds.set(folder.id, 'inbox')
    return { id: folder.id, name: folder.displayName, folder: 'inbox', kind: 'folder', path: folder.displayName, custom: true }
  }

  private listScope(kind: 'messages' | 'threads', options: ListOptions): string {
    return JSON.stringify([this.accountId, kind, this.folderPath(options.folder), options.folder === 'starred', options.search ?? '', Boolean(options.unreadOnly)])
  }

  private listCursor(kind: 'messages' | 'threads', options: ListOptions): { next?: string; seen: string[] } {
    if (options.cursor === undefined || options.cursor === null) return { seen: [] }
    try {
      if (options.cursor.length > 16 * 1024 * 1024) throw new Error()
      const [encoded, signature, extra] = options.cursor.split('.')
      if (!encoded || !signature || extra) throw new Error()
      const expected = createHmac('sha256', this.cursorKey).update(encoded).digest('base64url')
      if (signature.length !== expected.length || !timingSafeEqual(Buffer.from(signature), Buffer.from(expected))) throw new Error()
      const value = JSON.parse(decodeBase64Url(encoded).toString('utf8'))
      if (value.version !== 1 || value.scope !== this.listScope(kind, options) || typeof value.next !== 'string' ||
        !Array.isArray(value.seen) || value.seen.length > 20_000 || value.seen.some((id: unknown) => typeof id !== 'string' || !id || id.length > 4096)) throw new Error()
      const url = new URL(this.resolveUrl(value.next))
      const base = new URL(this.baseUrl)
      if (!this.isListResource(url.pathname, options.folder)) throw new Error()
      return { next: value.next, seen: value.seen }
    } catch { throw new ProviderCursorExpiredError('outlook', 'Graph list cursor does not match this account, resource or selection') }
  }

  /** Graph nextLinks address folders in OData key form (`mailFolders('inbox')`); compare in segment form. */
  private isListResource(pathname: string, folder: MailFolder | undefined): boolean {
    try {
      const actual = decodeURIComponent(pathname).replace(/\/mailFolders\('((?:[^']|'')+)'\)\//, (_, id: string) => `/mailFolders/${id.replace(/''/g, "'")}/`)
      return actual === decodeURIComponent(new URL(this.baseUrl).pathname.replace(/\/$/, '') + this.folderPath(folder))
    } catch { return false }
  }

  private encodeListCursor(kind: 'messages' | 'threads', options: ListOptions, next: string | undefined, seen: string[]): string | null {
    if (!next) return null
    const target = new URL(this.resolveUrl(next)), base = new URL(this.baseUrl)
    if (!this.isListResource(target.pathname, options.folder)) throw new ProviderCursorExpiredError('outlook', 'Graph list continuation changed resource')
    const encoded = encodeBase64Url(JSON.stringify({ version: 1, scope: this.listScope(kind, options), next, seen }))
    if (seen.length > 20_000 || encoded.length > 16 * 1024 * 1024 - 64) throw new ProviderCursorExpiredError('outlook', 'Graph list continuation exceeded its bounded identity budget')
    return `${encoded}.${createHmac('sha256', this.cursorKey).update(encoded).digest('base64url')}`
  }

  private async listPage(options: ListOptions, next?: string): Promise<GraphCollection<GraphMessage>> {
    const limit = clampLimit(options.limit)
    const params = new URLSearchParams({ $top: String(limit), $select: MESSAGE_FIELDS })
    const filters: string[] = []
    if (options.unreadOnly) filters.push('isRead eq false')
    if (options.folder === 'starred') filters.push("flag/flagStatus eq 'flagged'")
    if (filters.length) params.set('$filter', filters.join(' and '))
    if (options.search) params.set('$search', `"${options.search.replace(/"/g, '\\"')}"`)
    else params.set('$orderby', 'receivedDateTime desc')
    const result = await this.collection<GraphMessage>(next ?? `${this.folderPath(options.folder)}?${params}`, {}, limit)
    if (next && result['@odata.nextLink'] && this.resolveUrl(result['@odata.nextLink']) === this.resolveUrl(next)) throw new ProviderCursorExpiredError('outlook', 'Graph list continuation did not advance')
    return result
  }

  async listMessages(options: ListOptions = {}): Promise<ProviderListResult<MailMessage>> {
    const cursor = this.listCursor('messages', options)
    const result = await this.listPage(options, cursor.next)
    const items = await this.hydrateMessages(result.value, options.folder, Boolean(options.search))
    const nextCursor = this.encodeListCursor('messages', options, result['@odata.nextLink'], [])
    return { items, nextCursor, hasMore: !!nextCursor, ...(result['@odata.count'] === undefined ? {} : { total: result['@odata.count'] }) }
  }

  async listThreads(options: ListOptions = {}): Promise<ProviderListResult<MailThread>> {
    const cursor = this.listCursor('threads', options), seen = new Set(cursor.seen)
    const page = await this.listPage(options, cursor.next)
    const items: MailThread[] = []
    for (const message of page.value) {
      const id = typeof message.conversationId === 'string' && message.conversationId ? message.conversationId : message.id
      if (seen.has(id)) continue
      if (seen.size >= 20_000) throw new ProviderCursorExpiredError('outlook', 'Graph conversation listing exceeded its bounded identity budget')
      seen.add(id)
      items.push(await this.getThread(id))
    }
    const nextCursor = this.encodeListCursor('threads', options, page['@odata.nextLink'], [...seen])
    return { items, nextCursor, hasMore: !!nextCursor }
  }

  private async messageDetails(messageId: string, folderHint?: MailFolder, policy?: RequestPolicy): Promise<MailMessage> {
    const message = await this.request<GraphMessage>(
      `/me/messages/${encodeURIComponent(messageId)}?$select=${encodeURIComponent(MESSAGE_FIELDS)}`,
      {}, undefined, policy,
    )
    return this.hydrate(message, folderHint, policy)
  }

  getMessage(messageId: string): Promise<MailMessage> {
    return this.messageDetails(messageId)
  }

  async getThread(threadId: string): Promise<MailThread> {
    const escaped = threadId.replace(/'/g, "''")
    const params = new URLSearchParams({
      $filter: `conversationId eq '${escaped}'`,
      $select: MESSAGE_FIELDS,
      $top: '100',
    })
    const messages: MailMessage[] = []
    let path: string | undefined = `/me/messages?${params}`
    const seen = new Set<string>()
    let retainedBytes = 0
    while (path) {
      const url = this.resolveUrl(path)
      if (seen.has(url)) throw new ProviderCursorExpiredError('outlook', 'Graph thread pagination cursor repeated')
      seen.add(url)
      const page: GraphCollection<GraphMessage> = await this.collection<GraphMessage>(path)
      retainedBytes += Buffer.byteLength(JSON.stringify(page.value))
      if (messages.length + page.value.length > 20_000 || seen.size > 10_000 || retainedBytes > 16 * 1024 * 1024) throw new ProviderError('outlook', 'UPSTREAM', 'Graph conversation exceeds the bounded message budget')
      messages.push(...await this.hydrateMessages(page.value))
      path = page['@odata.nextLink']
    }
    return requireThread('outlook', [...new Map(messages.map((message) => [message.id, message])).values()], threadId)
  }

  async sync(cursor?: SyncCursor | string | null, options: SyncOptions = {}, context?: SyncContext): Promise<SyncResult> {
    const deadline = Date.now() + SYNC_DEADLINE_MS
    const signal = AbortSignal.timeout(SYNC_DEADLINE_MS)
    const current = normalizeCursor('outlook', cursor, 'delta')
    if (current && current.kind !== 'delta') {
      throw new ProviderCursorExpiredError('outlook', 'Graph synchronization requires a delta cursor')
    }
    if (current?.metadata?.accountId && current.metadata.accountId !== this.accountId) {
      throw new ProviderCursorExpiredError('outlook', 'Graph delta cursors cannot be reused for another account')
    }
    const folder = options.folder ?? current?.folder ?? 'inbox'
    if (['starred', 'scheduled', 'snoozed'].includes(folder)) throw new UnsupportedOperationError('outlook', `delta synchronization for ${folder}`)
    const folderId = GRAPH_FOLDERS[folder] ?? folder
    if (current?.folder && current.folder !== folder) {
      throw new ProviderCursorExpiredError('outlook', 'Graph delta cursors can only be reused for their original folder')
    }

    const limit = clampLimit(options.limit)
    const initialPath = `/me/mailFolders/${encodeURIComponent(folderId)}/messages/delta?$select=${encodeURIComponent(MESSAGE_FIELDS)}`
    const pagePolicy = { mode: 'sync-page', deadline, signal } as const
    let result: GraphCollection<GraphMessage>
    let fullSync = !current || current.metadata?.snapshot === 'true'
    try {
      result = await this.collection<GraphMessage>(current?.value ?? initialPath, {}, limit, pagePolicy)
    } catch (error) {
      const details = error instanceof ProviderError && error.details && typeof error.details === 'object'
        ? error.details as { error?: { code?: string } }
        : undefined
      if (current && error instanceof ProviderError && (error.status === 410 || details?.error?.code === 'syncStateNotFound')) {
        result = await this.collection<GraphMessage>(initialPath, {}, limit, pagePolicy)
        fullSync = true
      } else {
        throw error
      }
    }

    const changes = new Map<string, GraphMessage>()
    for (const message of result.value) {
      const prior = changes.get(message.id)
      changes.set(message.id, prior && stateFieldsOnly(message) && !prior['@removed'] ? { ...prior, ...message } : message)
    }
    const changed = [...changes.values()].filter(message => !message['@removed'])
    const completeIds = new Set(changed.filter(isCompleteGraphMessage).map(message => message.id))
    const states = changed.length ? context?.knownMessageStates
      ?? context?.lookupMessageStates?.(changed.map(message => message.id), [...completeIds]) ?? options.knownMessageStates : undefined
    const known = new Map(states?.map(state => [state.id, state]))
    const removedMessageIds: string[] = []
    const messageStates: NonNullable<SyncResult['messageStates']> = []
    const details: DeltaItem[] = []
    for (const change of changes.values()) {
      if (change['@removed']) {
        removedMessageIds.push(change.id)
        continue
      }
      validateGraphFlags(change)
      const prior = known.get(change.id)
      const parent = change.parentFolderId
      const mapped = parent && (this.folderIds.get(parent) ?? (parent === folderId ? folder : classifyFolder(parent)))
      const sameParent = !parent || (prior?.parentFolderId && prior.parentFolderId !== prior.folder
        ? parent === prior.parentFolderId : mapped === prior?.folder)
      const complete = completeIds.has(change.id)
      const sameFolder = folder !== 'drafts' && change.isDraft !== true && prior?.folder !== 'drafts'
        && (!prior?.folder || prior.folder === folder) && sameParent
      if (!prior || !sameFolder || !(stateFieldsOnly(change) || complete && prior.folder === folder && matchesKnownContent(change, prior))) {
        const message = complete && prior ? { ...change, isRead: change.isRead ?? prior.isRead,
          flag: change.flag ?? { flagStatus: prior.isStarred ? 'flagged' as const : 'notFlagged' as const } } : change
        details.push({ message, fetchDetails: !complete, folder: mapped || folder })
        continue
      }
      const isRead = change.isRead ?? prior.isRead
      const isStarred = change.flag ? change.flag.flagStatus === 'flagged' : prior.isStarred
      if (isRead !== prior.isRead || isStarred !== prior.isStarred) messageStates.push({ id: change.id, isRead, isStarred })
    }
    const { messages, hasDeferred, retryAfter } = await this.hydrateDelta(details, { mode: 'sync', deadline, signal })
    if (hasDeferred && !messages.length && !messageStates.length && !removedMessageIds.length) {
      throw new ProviderRateLimitError('outlook', undefined, { retryAfter })
    }
    const nextLink = result['@odata.nextLink']
    const deltaLink = result['@odata.deltaLink']
    const nextCursor = nextLink || deltaLink
      ? {
        provider: 'outlook' as const,
        kind: 'delta' as const,
        value: (nextLink ?? deltaLink)!,
        folder,
        metadata: { accountId: this.accountId, ...(nextLink && fullSync ? { snapshot: 'true' } : {}) },
      }
      : null
    return {
      messages,
      ...(messageStates.length ? { messageStates } : {}),
      ...(hasDeferred ? { deferred: { retryAfter } } : {}),
      threads: buildThreads(messages),
      deletedMessageIds: [],
      removedMessageIds,
      cursor: nextCursor,
      hasMore: Boolean(nextLink),
      fullSync,
      snapshotComplete: fullSync && !nextLink,
      ...(!nextLink && deltaLink ? { recentCursor: nextCursor } : {}),
    }
  }

  async send(input: SendInput, context?: SendContext): Promise<SendResult> {
    if (input.accountId !== undefined && input.accountId !== this.accountId) {
      throw new ProviderAuthorizationError('outlook', 'The message belongs to a different account')
    }
    if (input.scheduledAt) throw new UnsupportedOperationError('outlook', 'scheduled sending')
    const html = input.bodyHtml ?? input.html
    const payload: Record<string, unknown> = {
      subject: input.subject,
      body: { contentType: html === undefined ? 'Text' : 'HTML', content: html ?? input.bodyText ?? input.text ?? input.body ?? '' },
      toRecipients: recipientPayload(input.to),
      ccRecipients: recipientPayload(input.cc),
      bccRecipients: recipientPayload(input.bcc),
      ...(input.from ? { from: recipientPayload(input.from)[0] } : {}),
      ...(!input.threadId && !input.sourceMessageId && input.headers ? {
        internetMessageHeaders: Object.entries(input.headers).map(([name, value]) => ({ name, value })),
      } : {}),
    }
    const attachments = (input.attachments ?? []).map((attachment) => ({
      '@odata.type': '#microsoft.graph.fileAttachment',
      name: attachment.filename,
      contentType: attachment.contentType ?? 'application/octet-stream',
      contentBytes: attachmentContent(attachment).toString('base64'),
      ...(attachment.inline ? { isInline: true } : {}),
      ...(attachment.contentId ? { contentId: attachment.contentId } : {}),
    }))

    let draft: GraphMessage | undefined
    let sendDispatched = false
    const signal = context?.signal
    const continuation = { mode: 'continuation' } as const
    const reply = input.sourceMessageId || input.threadId
    try {
      if (reply) {
        const original = input.sourceMessageId ? await this.getMessage(input.sourceMessageId)
          : (await this.getThread(input.threadId!)).messages.at(-1)!
        const action = input.replyAll ? 'createReplyAll' : 'createReply'
        draft = await this.request<GraphMessage>(`/me/messages/${encodeURIComponent(original.id)}/${action}`, { method: 'POST', signal })
        const patched = await this.request<GraphMessage>(`/me/messages/${encodeURIComponent(draft.id)}`, {
          method: 'PATCH',
          body: JSON.stringify(payload), signal,
        }, undefined, continuation)
        if (patched?.id) draft = patched
        for (const attachment of attachments) {
          await this.request<GraphAttachment>(`/me/messages/${encodeURIComponent(draft.id)}/attachments`, {
            method: 'POST',
            body: JSON.stringify(attachment), signal,
          }, undefined, continuation)
        }
      } else {
        if (attachments.length) payload.attachments = attachments
        draft = await this.request<GraphMessage>('/me/messages', { method: 'POST', body: JSON.stringify(payload), signal })
      }
      await this.request<void>(`/me/messages/${encodeURIComponent(draft.id)}/send`, { method: 'POST', signal }, undefined, {
        mode: 'continuation', onDispatch: () => { sendDispatched = true; context?.onDispatch() },
      })
    } catch (cause) {
      if (!draft && (cause instanceof ProviderError && cause.code === 'AUTHENTICATION'
        || cause instanceof ProviderRateLimitError && (cause.status === undefined || cause.status === 429))) throw cause
      // Rejection before sending, or an explicit Graph refusal to send, can
      // restore the local draft. Neither path can replay draft creation.
      if (!sendDispatched || cause instanceof ProviderError && [400, 401, 403, 404, 422, 429].includes(cause.status ?? 0)) {
        throw new ProviderSendNotDispatchedError('outlook', cause)
      }
      throw new ProviderError('outlook', 'UPSTREAM', 'Graph send acceptance could not be confirmed', { cause })
    }
    return {
      id: draft.id,
      ...(draft.conversationId ? { threadId: draft.conversationId } : {}),
      ...(draft.internetMessageId ? { messageId: draft.internetMessageId } : {}),
    }
  }

  async mutate(messageId: string, mutation: MessageMutation): Promise<MailMessage | null> {
    if (mutation.snoozedUntil !== undefined) throw new UnsupportedOperationError('outlook', 'snoozing')
    if (mutation.deletePermanently) throw new UnsupportedOperationError('outlook', 'permanent deletion')
    const destination = mutation.folder ?? (mutation.isArchived === undefined ? undefined : mutation.isArchived ? 'archive' : 'inbox')
    if (destination === 'scheduled' || destination === 'snoozed') {
      throw new UnsupportedOperationError('outlook', `moving messages to ${destination}`)
    }

    const path = `/me/messages/${encodeURIComponent(messageId)}`
    const changes: Record<string, unknown> = {}
    if (mutation.isRead !== undefined) changes.isRead = mutation.isRead
    if (mutation.isStarred !== undefined) changes.flag = { flagStatus: mutation.isStarred ? 'flagged' : 'notFlagged' }
    if (mutation.addLabels?.length || mutation.removeLabels?.length) {
      const message = await this.getMessage(messageId)
      const categories = new Set(message.labels)
      for (const label of mutation.addLabels ?? []) categories.add(label)
      for (const label of mutation.removeLabels ?? []) categories.delete(label)
      changes.categories = [...categories]
    }
    const foreground = { mode: 'foreground' } as const
    const continuation = { mode: 'continuation' } as const
    let wrote = false
    const write = async (target: string, method: string, body: unknown) => {
      const result = await this.request<GraphMessage>(target, { method, body: JSON.stringify(body) }, undefined, wrote ? continuation : foreground)
      wrote = true
      return result
    }
    try {
      if (Object.keys(changes).length) await write(path, 'PATCH', changes)
      if (destination === 'starred') await write(path, 'PATCH', { flag: { flagStatus: 'flagged' } })
      else if (destination) {
        const moved = await write(`${path}/move`, 'POST', { destinationId: GRAPH_FOLDERS[destination] ?? destination })
        if (moved.parentFolderId) this.folderIds.set(moved.parentFolderId, destination)
        return await this.hydrate(moved, destination, continuation)
      }
      return await this.messageDetails(messageId, undefined, wrote ? continuation : foreground)
    } catch (error) {
      if (wrote) throw new ProviderMutationError('outlook')
      throw error
    }
  }

  async getAttachment(messageId: string, attachmentId: string): Promise<AttachmentData> {
    const attachment = await this.request<GraphAttachment>(
      `/me/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}?$select=${ATTACHMENT_FIELDS}`,
    )
    const path = `/me/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}/$value`
    const normalized = this.normalizeAttachment(attachment, messageId)
    return this.limited(async signal => {
      const response = await providerRequest('outlook', this.fetcher, this.resolveUrl(path), { headers: this.headers(), signal }, this.credentials.timeoutMs)
      return {
        attachment: normalized,
        content: await providerBytes('outlook', response),
        filename: normalized.filename,
        contentType: response.headers.get('content-type') ?? normalized.contentType,
      }
    }, { mode: 'foreground' })
  }

  async disconnect(): Promise<void> { this.requests.abort() }
}
