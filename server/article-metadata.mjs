import { lookup } from 'node:dns/promises'
import { BlockList, isIP } from 'node:net'
import { get as getHttp } from 'node:http'
import { get as getHttps } from 'node:https'

const endpointPath = '/api/article-metadata'
const maxUrls = 100
const maxRequestBytes = 64 * 1024
const maxResponseBytes = 1024 * 1024
const requestTimeoutMs = 8000
const maxRedirects = 5
const blockedAddresses = new BlockList()
const publicIpv6Addresses = new BlockList()
publicIpv6Addresses.addSubnet('2000::', 3, 'ipv6')

for (const subnet of [
  ['0.0.0.0', 8, 'ipv4'],
  ['10.0.0.0', 8, 'ipv4'],
  ['100.64.0.0', 10, 'ipv4'],
  ['127.0.0.0', 8, 'ipv4'],
  ['169.254.0.0', 16, 'ipv4'],
  ['172.16.0.0', 12, 'ipv4'],
  ['192.0.0.0', 24, 'ipv4'],
  ['192.0.2.0', 24, 'ipv4'],
  ['192.88.99.0', 24, 'ipv4'],
  ['192.168.0.0', 16, 'ipv4'],
  ['198.18.0.0', 15, 'ipv4'],
  ['198.51.100.0', 24, 'ipv4'],
  ['203.0.113.0', 24, 'ipv4'],
  ['224.0.0.0', 4, 'ipv4'],
  ['240.0.0.0', 4, 'ipv4'],
]) {
  blockedAddresses.addSubnet(subnet[0], subnet[1], subnet[2])
}

for (const subnet of [
  ['::', 128],
  ['::1', 128],
  ['64:ff9b:1::', 48],
  ['100::', 64],
  ['2001:db8::', 32],
  ['2002::', 16],
  ['fc00::', 7],
  ['fe80::', 10],
  ['ff00::', 8],
]) {
  blockedAddresses.addSubnet(subnet[0], subnet[1], 'ipv6')
}

function isPublicAddress(address) {
  const family = isIP(address)
  if (family === 0) return false
  if (family === 6 && !publicIpv6Addresses.check(address, 'ipv6')) return false
  return !blockedAddresses.check(address, family === 4 ? 'ipv4' : 'ipv6')
}

export function validateArticleUrl(input) {
  if (typeof input !== 'string' || input.length > 4096) {
    throw new Error('invalid-url')
  }

  let url
  try {
    url = new URL(input)
  } catch {
    throw new Error('invalid-url')
  }

  if (
    !['http:', 'https:'].includes(url.protocol) ||
    url.username ||
    url.password ||
    (url.port && url.port !== (url.protocol === 'https:' ? '443' : '80'))
  ) {
    throw new Error('invalid-url')
  }

  const hostname = url.hostname.replace(/^\[|\]$/g, '').toLowerCase()
  if (
    !hostname ||
    hostname === 'localhost' ||
    hostname.endsWith('.localhost') ||
    hostname.endsWith('.local') ||
    hostname.endsWith('.internal') ||
    (isIP(hostname) && !isPublicAddress(hostname))
  ) {
    throw new Error('invalid-url')
  }

  url.hash = ''
  return url
}

async function resolvePublicAddresses(hostname) {
  const family = isIP(hostname)
  const addresses = family
    ? [{ address: hostname, family }]
    : await lookup(hostname, { all: true, verbatim: true })

  if (!addresses.length || addresses.some(({ address }) => !isPublicAddress(address))) {
    throw new Error('blocked-address')
  }
  return addresses
}

async function requestHtml(url, {
  accept = 'text/html,application/xhtml+xml',
  contentTypes = ['text/html', 'application/xhtml+xml'],
} = {}) {
  const hostname = url.hostname.replace(/^\[|\]$/g, '')
  const addresses = await resolvePublicAddresses(hostname)
  const address = addresses[0]
  const request = url.protocol === 'https:' ? getHttps : getHttp

  return new Promise((resolve, reject) => {
    const req = request(url, {
      headers: {
        accept,
        'accept-encoding': 'identity',
        'user-agent': 'PressFillArticleMetadata/1.0',
      },
      lookup: (_host, options, callback) => {
        if (options?.all) {
          callback(null, addresses)
          return
        }
        callback(null, address.address, address.family)
      },
    }, (res) => {
      const status = res.statusCode ?? 0
      const location = res.headers.location

      if ([301, 302, 303, 307, 308].includes(status) && location) {
        res.resume()
        resolve({ status, location })
        return
      }

      if (status < 200 || status >= 300) {
        res.resume()
        resolve({ status })
        return
      }

      const contentType = String(res.headers['content-type'] ?? '').toLowerCase()
      const contentEncoding = String(res.headers['content-encoding'] ?? 'identity').toLowerCase()
      if (
        !contentTypes.some((type) => contentType.includes(type)) ||
        contentEncoding !== 'identity'
      ) {
        res.resume()
        resolve({ status, unsupported: true })
        return
      }

      const chunks = []
      let totalBytes = 0
      res.on('data', (chunk) => {
        totalBytes += chunk.length
        if (totalBytes > maxResponseBytes) {
          req.destroy(new Error('response-too-large'))
          return
        }
        chunks.push(chunk)
      })
      res.on('end', () => resolve({ status, html: Buffer.concat(chunks).toString('utf8') }))
      res.on('error', reject)
    })

    req.setTimeout(requestTimeoutMs, () => req.destroy(new Error('request-timeout')))
    req.on('error', reject)
    req.end()
  })
}

async function fetchPublicContent(input, options) {
  let url = validateArticleUrl(input)
  for (let redirect = 0; redirect <= maxRedirects; redirect += 1) {
    const response = await requestHtml(url, options)
    if (response.location) {
      if (redirect === maxRedirects) throw new Error('too-many-redirects')
      const nextUrl = validateArticleUrl(new URL(response.location, url).href)
      if (url.protocol === 'https:' && nextUrl.protocol !== 'https:') {
        throw new Error('insecure-redirect')
      }
      url = nextUrl
      continue
    }

    if (response.html === undefined) {
      throw new Error(response.unsupported ? 'unsupported-response' : 'http-error')
    }
    return response.html
  }
  throw new Error('too-many-redirects')
}

const fetchArticleHtml = (url) => fetchPublicContent(url)

async function fetchPublicJson(input) {
  const body = await fetchPublicContent(input, {
    accept: 'application/json',
    contentTypes: ['application/json'],
  })
  return JSON.parse(body)
}

function decodeEntities(value) {
  return value
    .replace(/&#x([0-9a-f]+);?/gi, (_, hex) => String.fromCodePoint(Number.parseInt(hex, 16)))
    .replace(/&#(\d+);?/g, (_, decimal) => String.fromCodePoint(Number.parseInt(decimal, 10)))
    .replace(/&amp;/gi, '&')
    .replace(/&quot;/gi, '"')
    .replace(/&apos;/gi, "'")
    .replace(/&#39;/gi, "'")
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&nbsp;/gi, ' ')
}

function cleanText(value) {
  return decodeEntities(value.replace(/<[^>]*>/g, ' '))
    .replace(/\s+/g, ' ')
    .trim()
}

function parseAttributes(tag) {
  const attributes = new Map()
  const source = tag.replace(/^<\w+\b|\/?>$/g, '')
  const pattern = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))/g
  for (const match of source.matchAll(pattern)) {
    attributes.set(match[1].toLowerCase(), decodeEntities(match[2] ?? match[3] ?? match[4] ?? ''))
  }
  return attributes
}

function extractMarkedElements(html, selectors) {
  const elements = []
  const stack = []
  const voidElements = new Set([
    'area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input', 'link',
    'meta', 'param', 'source', 'track', 'wbr',
  ])
  const tags = /<\/?([a-z][\w:-]*)\b[^>]*>/gi
  let match

  while ((match = tags.exec(html)) !== null) {
    const tagName = match[1].toLowerCase()
    const isClosing = match[0].startsWith('</')

    if (isClosing) {
      let stackIndex = stack.length - 1
      while (stackIndex >= 0 && stack[stackIndex].tagName !== tagName) stackIndex -= 1
      if (stackIndex < 0) continue

      for (let index = stack.length - 1; index >= stackIndex; index -= 1) {
        const entry = stack[index]
        if (entry.selector && entry.tagName === tagName) {
          elements.push({
            selector: entry.selector,
            html: html.slice(entry.contentStart, match.index),
          })
        }
      }
      stack.length = stackIndex
      continue
    }

    const attributes = parseAttributes(match[0])
    const selector = selectors.find((candidate) =>
      (candidate.tagName ? tagName === candidate.tagName : true) &&
      (candidate.className
        ? (attributes.get('class') ?? '').split(/\s+/).includes(candidate.className)
        : attributes.get(candidate.attribute) === candidate.value),
    )
    if (voidElements.has(tagName) || /\/\s*>$/.test(match[0])) continue
    stack.push({
      tagName,
      contentStart: tags.lastIndex,
      selector: selector?.name ?? '',
    })
  }

  return elements
}

function findJsonLdDate(html) {
  const dateKeys = ['datepublished', 'datecreated']
  const inspect = (value) => {
    if (!value || typeof value !== 'object') return ''
    if (Array.isArray(value)) {
      for (const item of value) {
        const found = inspect(item)
        if (found) return found
      }
      return ''
    }
    for (const key of dateKeys) {
      const entry = Object.entries(value).find(([name]) => name.toLowerCase() === key)?.[1]
      if (typeof entry === 'string' && entry.trim()) return entry.trim()
    }
    for (const entry of Object.values(value)) {
      const found = inspect(entry)
      if (found) return found
    }
    return ''
  }

  for (const match of html.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script\s*>/gi)) {
    const attributes = parseAttributes(`<script ${match[1]}>`)
    if (attributes.get('type')?.toLowerCase() !== 'application/ld+json') continue
    try {
      const found = inspect(JSON.parse(match[2].replace(/^\s*<!--|-->\s*$/g, '')))
      if (found) return found
    } catch {
      continue
    }
  }
  return ''
}

export function extractArticleMetadata(html) {
  const metadata = new Map()
  for (const match of html.matchAll(/<meta\b[^>]*>/gi)) {
    const attributes = parseAttributes(match[0])
    const key = (attributes.get('property') || attributes.get('name') || '').toLowerCase()
    const content = cleanText(attributes.get('content') ?? '')
    if (key && content && !metadata.has(key)) metadata.set(key, content)
  }

  let title = metadata.get('og:title') || metadata.get('twitter:title') || metadata.get('title') || ''
  if (!title) {
    const titleTag = html.match(/<title\b[^>]*>([\s\S]*?)<\/title\s*>/i)
    if (titleTag) title = cleanText(titleTag[1])
  }

  let publishedAt = ''
  for (const key of [
    'article:published_time',
    'datepublished',
    'date',
    'pubdate',
    'dc.date.issued',
    'dc.date',
  ]) {
    const value = metadata.get(key)
    if (value) {
      publishedAt = value
      break
    }
  }
  if (!publishedAt) publishedAt = findJsonLdDate(html)
  if (!publishedAt) {
    const timeTag = html.match(/<time\b[^>]*>/i)
    publishedAt = timeTag ? parseAttributes(timeTag[0]).get('datetime') ?? '' : ''
  }

  return { title, publishedAt }
}

function isSocialPlatformBoilerplate(value) {
  const text = value.trim().toLowerCase()
  return (
    !text ||
    /^(facebook|twitter|x)(\s*\(formerly twitter\))?$/i.test(text) ||
    /\b(on|posted on|profile on)\s+(facebook|twitter|x)\s*$/i.test(text) ||
    /\b(log in|sign up|join facebook|see more on facebook)\b/i.test(text)
  )
}

function trimSocialPostNoise(value) {
  return value
    .replace(/https?:\/\/\S+/gi, '')
    .replace(/(^|\s)#[\p{L}\p{N}_]+/gu, '$1')
    .replace(/\s+/g, ' ')
    .trim()
}

function firstSentence(value) {
  const text = trimSocialPostNoise(value)
  if (!text) return ''

  const promotional = /^(?:ad(?:vertisement)?\b|sponsored\b|paid partnership\b|promoted\b|คลิกเพื่อ|ติดตามเรา|สมัครเลย|ซื้อเลย|ดาวน์โหลดเลย|สนับสนุนโดย)/i
  if (promotional.test(text)) return ''

  const sentence = text.match(/^.*?(?:[.!?。！？](?=\s|$)|$)/u)?.[0]?.trim() ?? ''
  return sentence.slice(0, 30000)
}

function extractInstagramDescription(html) {
  for (const match of html.matchAll(/<meta\b[^>]*>/gi)) {
    const attributes = parseAttributes(match[0])
    const property = (attributes.get('property') || attributes.get('name') || '').toLowerCase()
    if (property !== 'og:description') continue
    const description = attributes.get('content') ?? ''
    const post = description.match(
      /^\s*[\d,.]+\s*(?:likes?|views?)\s*,?\s*[\d,.]*\s*comments?\s*-\s*[^:]+?(?:\s+on Instagram)?:\s*["“](.+?)["”]\s*$/i,
    )
    if (post) return firstSentence(post[1])
  }
  return ''
}

export function extractSocialHeadline(html, platform = '') {
  const content = html.replace(/<(script|style)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, '')
  const postContainers = extractMarkedElements(content, [
    { name: 'facebook-post', attribute: 'data-ad-preview', value: 'message' },
    { name: 'facebook-post', attribute: 'data-testid', value: 'post_message' },
    { name: 'facebook-post', className: 'userContent' },
    { name: 'x-post', attribute: 'data-testid', value: 'tweetText' },
    { name: 'instagram-post', attribute: 'data-testid', value: 'post-caption' },
    { name: 'instagram-post', className: 'CaptionText' },
    { name: 'x-oembed', tagName: 'blockquote' },
  ])

  for (const post of postContainers) {
    const postBody = cleanText(post.html)
    if (!postBody || isSocialPlatformBoilerplate(postBody)) continue
    const postHeading = post.html.match(/<h[1-6]\b[^>]*>([\s\S]*?)<\/h[1-6]\s*>/i)
    const firstParagraph = post.selector === 'x-oembed'
      ? post.html.match(/<p\b[^>]*>([\s\S]*?)<\/p\s*>/i)
      : null
    const headline = firstSentence(
      postHeading
        ? cleanText(postHeading[1])
        : firstParagraph
          ? cleanText(firstParagraph[1])
          : postBody,
    )
    if (headline) return headline
  }
  if (platform === 'instagram') return extractInstagramDescription(content)
  return ''
}

function getSocialEmbedUrl(url, platform) {
  const parsedUrl = validateArticleUrl(url)
  if (platform === 'facebook') {
    const embedUrl = new URL('https://www.facebook.com/plugins/post.php')
    embedUrl.searchParams.set('href', parsedUrl.href)
    embedUrl.searchParams.set('show_text', 'true')
    embedUrl.searchParams.set('width', '500')
    return embedUrl.href
  }
  if (platform === 'instagram') {
    const match = parsedUrl.pathname.match(/^\/(p|reel|tv)\/([^/]+)/i)
    if (!match) return ''
    return `https://www.instagram.com/${match[1]}/${match[2]}/embed/captioned/`
  }
  if (platform === 'x') {
    const embedUrl = new URL('https://publish.twitter.com/oembed')
    embedUrl.searchParams.set('url', parsedUrl.href)
    embedUrl.searchParams.set('omit_script', 'true')
    embedUrl.searchParams.set('dnt', 'true')
    return embedUrl.href
  }
  return ''
}

async function getSocialPostHtml(url, platform) {
  const directHtml = await fetchArticleHtml(url)
  if (extractSocialHeadline(directHtml, platform)) return directHtml

  const embedUrl = getSocialEmbedUrl(url, platform)
  if (!embedUrl) return directHtml

  try {
    if (platform === 'x') {
      const embed = await fetchPublicJson(embedUrl)
      if (typeof embed.html === 'string') return embed.html
      return directHtml
    }
    return await fetchArticleHtml(embedUrl)
  } catch {
    return directHtml
  }
}

async function getArticleMetadata(input) {
  const article = typeof input === 'string'
    ? { url: input, socialPost: false, platform: '' }
    : input
  try {
    const html = article.socialPost
      ? await getSocialPostHtml(article.url, article.platform)
      : await fetchArticleHtml(article.url)
    const metadata = extractArticleMetadata(html)
    if (article.socialPost) {
      metadata.title = extractSocialHeadline(html, article.platform)
    }
    const missing = [
      !metadata.title && 'หัวข้อ',
      !metadata.publishedAt && 'วันที่เผยแพร่',
    ].filter(Boolean)
    return {
      url: article.url,
      socialPost: article.socialPost,
      platform: article.platform,
      ...metadata,
      error: missing.length ? `ไม่พบ${missing.join('และ')}` : '',
    }
  } catch (error) {
    const message = error instanceof Error ? error.message : ''
    const errorMessage = message === 'invalid-url'
      ? 'URL ไม่ถูกต้องหรือไม่อนุญาต'
      : message === 'blocked-address'
        ? 'URL ชี้ไปยังเครือข่ายภายในหรือปลายทางที่ไม่อนุญาต'
        : 'ไม่สามารถอ่านหน้าเว็บนี้ได้'
    return {
      url: article.url,
      socialPost: article.socialPost,
      platform: article.platform,
      title: '',
      publishedAt: '',
      error: article.socialPost ? 'ไม่สามารถอ่านข้อความโพสต์ได้' : errorMessage,
    }
  }
}

async function readJsonBody(req) {
  if (req.body !== undefined) {
    const body = req.body
    const serialized = typeof body === 'string' || Buffer.isBuffer(body)
      ? body
      : JSON.stringify(body)
    if (Buffer.byteLength(serialized) > maxRequestBytes) {
      throw new Error('request-too-large')
    }
    return typeof body === 'string' || Buffer.isBuffer(body)
      ? JSON.parse(body.toString())
      : body
  }

  const chunks = []
  let totalBytes = 0
  for await (const chunk of req) {
    totalBytes += chunk.length
    if (totalBytes > maxRequestBytes) throw new Error('request-too-large')
    chunks.push(chunk)
  }
  return JSON.parse(Buffer.concat(chunks).toString('utf8'))
}

async function mapWithLimit(values, limit, mapper) {
  const results = new Array(values.length)
  let nextIndex = 0
  const workers = Array.from({ length: Math.min(limit, values.length) }, async () => {
    while (nextIndex < values.length) {
      const index = nextIndex
      nextIndex += 1
      results[index] = await mapper(values[index])
    }
  })
  await Promise.all(workers)
  return results
}

function sendJson(res, status, body) {
  const data = JSON.stringify(body)
  res.writeHead(status, {
    'content-type': 'application/json; charset=utf-8',
    'cache-control': 'no-store',
    'content-length': Buffer.byteLength(data),
    'x-content-type-options': 'nosniff',
  })
  res.end(data)
}

function isSameOriginRequest(req) {
  const host = req.headers.host?.toLowerCase()
  const originHeader = req.headers.origin
  if (
    !host ||
    !originHeader ||
    !/^(?:[a-z0-9.-]+|\[[0-9a-f:]+\])(?::\d{1,5})?$/.test(host)
  ) {
    return false
  }
  try {
    const origin = new URL(originHeader)
    if (!['http:', 'https:'].includes(origin.protocol)) return false

    const localHost = /^(localhost|127\.0\.0\.1|\[::1\])(?::\d{1,5})?$/.test(host)
    if (origin.protocol !== 'https:' && !(origin.protocol === 'http:' && localHost)) {
      return false
    }
    return new URL(`${origin.protocol}//${host}`).origin === origin.origin
  } catch {
    return false
  }
}

export async function handleArticleMetadata(req, res) {
  if (req.method !== 'POST') {
    sendJson(res, 405, { error: 'method-not-allowed' })
    return
  }
  if (!isSameOriginRequest(req)) {
    sendJson(res, 403, { error: 'same-origin-only' })
    return
  }

  try {
    const body = await readJsonBody(req)
    const articles = body?.articles ?? body?.urls
    if (
      !Array.isArray(articles) ||
      articles.length > maxUrls ||
      articles.some((article) =>
        typeof article !== 'string' &&
        (
          !article ||
          typeof article.url !== 'string' ||
          (
            (article.socialPost !== undefined && typeof article.socialPost !== 'boolean') ||
            (article.platform !== undefined &&
              !['', 'facebook', 'instagram', 'x'].includes(article.platform)) ||
            (article.firstParagraph !== undefined && typeof article.firstParagraph !== 'boolean')
          )
        ),
      )
    ) {
      sendJson(res, 400, { error: `ส่ง URL ได้ไม่เกิน ${maxUrls} รายการต่อครั้ง` })
      return
    }
    const normalizedArticles = articles.map((article) =>
      typeof article === 'string'
        ? { url: article, socialPost: false }
        : {
            url: article.url,
            socialPost: article.socialPost ?? article.firstParagraph ?? false,
            platform: article.platform ?? '',
          },
    )
    const results = await mapWithLimit(normalizedArticles, 6, getArticleMetadata)
    sendJson(res, 200, { results })
  } catch (error) {
    if (error instanceof Error && error.message === 'request-too-large') {
      sendJson(res, 413, { error: 'request-too-large' })
      return
    }
    if (error instanceof SyntaxError) {
      sendJson(res, 400, { error: 'invalid-json' })
      return
    }
    sendJson(res, 500, { error: 'metadata-request-failed' })
  }
}

export function createArticleMetadataMiddleware() {
  return (req, res, next) => {
    let pathname
    try {
      pathname = new URL(req.url ?? '/', 'http://vite.local').pathname
    } catch {
      next()
      return
    }
    if (pathname !== endpointPath) {
      next()
      return
    }
    void handleArticleMetadata(req, res)
  }
}
