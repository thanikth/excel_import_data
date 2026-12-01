import assert from 'node:assert/strict'
import { createServer } from 'node:http'
import test from 'node:test'
import {
  extractArticleMetadata,
  extractSocialHeadline,
  handleArticleMetadata,
  validateArticleUrl,
} from './article-metadata.mjs'

test('extracts article title and published date from metadata', () => {
  const result = extractArticleMetadata(
    '<meta content="A &amp; B" property="og:title">' +
    '<meta content="2026-11-30T12:30:00Z" property="article:published_time">',
  )

  assert.deepEqual(result, {
    title: 'A & B',
    publishedAt: '2026-11-30T12:30:00Z',
  })
})

test('falls back to document title and JSON-LD publication date', () => {
  const result = extractArticleMetadata(
    '<title>Fallback title</title>' +
    '<script type="application/ld+json">{"datePublished":"2026-10-02"}</script>',
  )

  assert.deepEqual(result, {
    title: 'Fallback title',
    publishedAt: '2026-10-02',
  })
})

test('extracts the first main sentence from the actual Facebook post body', () => {
  const result = extractSocialHeadline(
    '<meta property="og:title" content="Breaking Travel News">' +
    '<div data-ad-preview="message"><p>Sheraton Hotels &amp; Resorts, part of Marriott Bonvoy’s global portfolio of over 30 extraordinary hotel brands, is bringing a distinctly local character to its hotels in Thailand this November.</p>' +
    '<p>Additional details should not be included.</p><span>#TravelNews</span></div>',
  )

  assert.equal(
    result,
    'Sheraton Hotels & Resorts, part of Marriott Bonvoy’s global portfolio of over 30 extraordinary hotel brands, is bringing a distinctly local character to its hotels in Thailand this November.',
  )
})

test('ignores the X account name and extracts tweetText only', () => {
  const result = extractSocialHeadline(
    '<meta property="og:title" content="World Travel News (@worldtravelnews) / X">' +
    '<article data-testid="tweet"><div data-testid="tweetText">A real announcement from the post. More details in the thread.</div>' +
    '<time datetime="2026-12-01T10:00:00Z">Dec 1</time></article>',
  )

  assert.equal(result, 'A real announcement from the post.')
})

test('extracts actual post text from the X oEmbed blockquote', () => {
  const result = extractSocialHeadline(
    '<blockquote class="twitter-tweet"><p>Actual tweet content, not the account name.</p>' +
    '<a href="https://twitter.com/example/status/1">December 1, 2026</a></blockquote>',
    'x',
  )

  assert.equal(result, 'Actual tweet content, not the account name.')
})

test('extracts Instagram caption text without the account or engagement metadata', () => {
  const result = extractSocialHeadline(
    '<div class="Caption"><div class="CaptionUsername">World Travel News</div>' +
    '<div class="CaptionText">A real announcement from the Instagram post. #Travel</div></div>',
    'instagram',
  )

  assert.equal(result, 'A real announcement from the Instagram post.')
})

test('extracts caption from Instagram post metadata only when it is explicitly quoted', () => {
  const result = extractSocialHeadline(
    '<meta property="og:description" content="1,234 likes, 21 comments - World Travel News on Instagram: &quot;A real announcement from the post.&quot;">',
    'instagram',
  )

  assert.equal(result, 'A real announcement from the post.')
})

test('does not use page title, account name, or social description as post content', () => {
  const result = extractSocialHeadline(
    '<title>Breaking Travel News</title>' +
    '<meta property="og:title" content="Breaking Travel News">' +
    '<meta property="og:description" content="Breaking Travel News shared a post.">',
  )

  assert.equal(result, '')
})

test('uses only first sentence from post body and removes hashtags and URLs', () => {
  const result = extractSocialHeadline(
    '<div data-testid="tweetText">A major event happened today. Full details at https://example.com #News #Update</div>',
  )

  assert.equal(result, 'A major event happened today.')
})

test('uses the exact inaccessible-post message when no actual post body is available', () => {
  const result = extractSocialHeadline('<title>Sign up for Facebook</title>')

  assert.equal(result, '')
})

test('rejects private URLs, unsupported protocols, and nonstandard ports', () => {
  assert.throws(() => validateArticleUrl('http://127.0.0.1/'))
  assert.throws(() => validateArticleUrl('http://localhost/'))
  assert.throws(() => validateArticleUrl('ftp://example.com/'))
  assert.throws(() => validateArticleUrl('https://example.com:8443/'))
  assert.equal(validateArticleUrl('https://example.com/article').href, 'https://example.com/article')
})

test('limits the metadata endpoint to same-origin localhost requests', async () => {
  const server = createServer((req, res) => void handleArticleMetadata(req, res))
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
  try {
    const { port } = server.address()
    const endpoint = `http://127.0.0.1:${port}/api/article-metadata`
    const body = JSON.stringify({
      articles: [{ url: 'http://127.0.0.1/', socialPost: true }],
    })
    const crossOrigin = await fetch(endpoint, {
      method: 'POST',
      headers: { 'content-type': 'application/json', origin: 'https://attacker.example' },
      body,
    })
    assert.equal(crossOrigin.status, 403)

    const sameOrigin = await fetch(endpoint, {
      method: 'POST',
      headers: { 'content-type': 'application/json', origin: `http://127.0.0.1:${port}` },
      body,
    })
    assert.equal(sameOrigin.status, 200)
    const result = await sameOrigin.json()
    assert.equal(result.results.length, 1)
    assert.equal(result.results[0].title, '')
    assert.equal(result.results[0].error, 'ไม่สามารถอ่านข้อความโพสต์ได้')
    assert.ok(result.results[0].error)
  } finally {
    await new Promise((resolve) => server.close(resolve))
  }
})

test('accepts same-origin HTTPS requests with Vercel-parsed JSON bodies', async () => {
  const req = {
    method: 'POST',
    headers: {
      host: 'excel-import-data.vercel.app',
      origin: 'https://excel-import-data.vercel.app',
    },
    body: {
      articles: [{ url: 'http://127.0.0.1/', socialPost: true }],
    },
  }
  const response = {
    headers: {},
    writeHead(status, headers) {
      this.status = status
      this.headers = headers
    },
    end(data) {
      this.data = data
    },
  }

  await handleArticleMetadata(req, response)

  assert.equal(response.status, 200)
  const result = JSON.parse(response.data)
  assert.equal(result.results.length, 1)
  assert.equal(result.results[0].title, '')
  assert.equal(result.results[0].error, 'ไม่สามารถอ่านข้อความโพสต์ได้')
})
