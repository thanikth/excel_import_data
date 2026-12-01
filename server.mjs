import { createReadStream, statSync } from 'node:fs'
import { createServer } from 'node:http'
import { extname, resolve, sep } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { handleArticleMetadata } from './server/article-metadata.mjs'

const root = fileURLToPath(new URL('.', import.meta.url))
const distRoot = resolve(root, 'dist')
const apiPath = '/api/article-metadata'
const contentTypes = new Map([
  ['.css', 'text/css; charset=utf-8'],
  ['.html', 'text/html; charset=utf-8'],
  ['.ico', 'image/x-icon'],
  ['.js', 'text/javascript; charset=utf-8'],
  ['.json', 'application/json; charset=utf-8'],
  ['.png', 'image/png'],
  ['.svg', 'image/svg+xml'],
  ['.webp', 'image/webp'],
])

function sendError(res, status, message) {
  res.writeHead(status, {
    'content-type': 'text/plain; charset=utf-8',
    'x-content-type-options': 'nosniff',
  })
  res.end(message)
}

function serveStatic(req, res, pathname) {
  if (req.method !== 'GET' && req.method !== 'HEAD') {
    sendError(res, 405, 'Method not allowed')
    return
  }

  let decodedPath
  try {
    decodedPath = decodeURIComponent(pathname)
  } catch {
    sendError(res, 400, 'Invalid path')
    return
  }

  const requestedPath = resolve(distRoot, `.${decodedPath}`)
  if (
    requestedPath !== distRoot &&
    !requestedPath.toLowerCase().startsWith(`${distRoot}${sep}`.toLowerCase())
  ) {
    sendError(res, 404, 'Not found')
    return
  }

  let filePath = requestedPath
  try {
    if (!statSync(filePath).isFile()) filePath = resolve(distRoot, 'index.html')
  } catch {
    filePath = resolve(distRoot, 'index.html')
  }
  try {
    const stats = statSync(filePath)
    res.writeHead(200, {
      'content-type': contentTypes.get(extname(filePath).toLowerCase()) ?? 'application/octet-stream',
      'content-length': stats.size,
      'x-content-type-options': 'nosniff',
    })
    if (req.method === 'HEAD') {
      res.end()
      return
    }
    createReadStream(filePath).pipe(res)
  } catch {
    sendError(res, 503, 'Build the app before starting the production server')
  }
}

export function startServer() {
  const server = createServer((req, res) => {
    let pathname
    try {
      pathname = new URL(req.url ?? '/', 'http://localhost').pathname
    } catch {
      sendError(res, 400, 'Invalid request URL')
      return
    }

    if (pathname === apiPath) {
      void handleArticleMetadata(req, res)
      return
    }
    if (pathname.startsWith('/api/')) {
      sendError(res, 404, 'Not found')
      return
    }
    serveStatic(req, res, pathname)
  })

  const port = Number(process.env.PORT ?? 4174)
  const host = process.env.HOST ?? '127.0.0.1'
  server.listen(port, host, () => {
    console.log(`PressFill is available at http://${host}:${port}`)
  })
  return server
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  startServer()
}
