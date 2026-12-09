// The server side of jsreport-open-editors:
// - /open-editors/editor/docx and /open-editors/editor/xlsx: the editor page (editorPage.js), sandboxed, or on
//   extensions.open-editors.address when that is set;
// - /docx-editor/* and /xlsx-editor/*: the editors' browser bundles and fonts, which the editor page loads;
// - /assets/office/:id/content: Studio's preview of a .docx / .xlsx asset shows the editor instead of Office Online;
// - with an address: its own listener, and a guard on Studio's address against requests from it.

const http = require('http')
const path = require('path')
const editorPage = require('./editorPage')
const wrapperPage = require('./wrapperPage')
const resolveDocx = require('./docxOptions')
const resolveXlsx = require('./xlsxOptions')
const { ensureOmfFonts, omfFontsDirectory } = require('./omfFonts')
const { maxBytes, isSandboxed, parseAddress, studioPorts, editorOrigin } = require('./config')

const NAME = /^[a-z0-9-]+$/
const PUBLIC_PATHS = ['/open-editors/editor/', '/docx-editor/', '/xlsx-editor/']
const resolvers = { docx: resolveDocx, xlsx: resolveXlsx }

// open-docx-editor's and open-xlsx-editor's open-metric-fonts releases (their OMF_VERSION) are the same
async function sameOmfRelease () {
  const { pathToFileURL } = require('url')
  const docx = path.join(path.dirname(require.resolve('open-docx-editor')), 'fonts', 'omf.js')
  const xlsx = path.join(path.dirname(require.resolve('open-xlsx-editor')), 'editor', 'omf.js')
  const [a, b] = await Promise.all([import(pathToFileURL(docx).href), import(pathToFileURL(xlsx).href)])
  return a.OMF_VERSION === b.OMF_VERSION
}

const isObject = (v) => v != null && typeof v === 'object' && !Array.isArray(v)
const woff2Stem = (file) => file.endsWith('.woff2') ? file.slice(0, -'.woff2'.length) : null

function sendText (res, status, text) {
  res.statusCode = status
  res.setHeader('Content-Type', 'text/plain; charset=utf-8')
  res.end(text)
}

module.exports = function (reporter, definition) {
  const options = definition.options = definition.options || {}
  const address = parseAddress(options, reporter.logger)

  if (address != null && studioPorts(reporter.options).includes(address.port)) {
    throw reporter.createError(`extensions.open-editors.address "${address.url}": port ${address.port} is Studio's own; the address must be another one than Studio's`)
  }

  let addressServer = null

  // the editor settings for asset previews (false: Office Online for that type)
  const assetSettings = (kind) => resolvers[kind]({ config: options[kind], kind: 'asset', logger: reporter.logger })

  reporter.initializeListeners.add('open-editors', () => {
    // static files with nothing secret, loaded by the sandboxed editor page or from the address (no session there)
    for (const route of PUBLIC_PATHS) {
      reporter.emit('export-public-route', route)
    }

    if (reporter.express) {
      reporter.express.exposeOptionsToApi(definition.name, {
        docx: assetSettings('docx') !== false,
        xlsx: assetSettings('xlsx') !== false
      })
    }
  })

  reporter.closeListeners.add('open-editors', () => {
    if (addressServer != null) {
      addressServer.close()
      addressServer = null
    }
  })

  if (address != null) {
    // the address is a separate site only if Studio's session can't be used from it; refused on Studio's address:
    // - requests with the address's Origin (e.g. a text/plain POST to /api/report, which needs no CORS preflight);
    // - non-GET requests with Origin 'null' (the same POST bounced through a redirect on another site);
    // - background requests (not a page navigation) from another site that carry Studio's session cookie
    reporter.on('before-express-configure', (app) => {
      app.use((req, res, next) => {
        if (req.openEditorsListener === true) {
          return next()
        }

        const editorFile = req.method === 'GET' && PUBLIC_PATHS.some((prefix) => req.path.startsWith(prefix))
        const origin = req.headers.origin
        const site = req.headers['sec-fetch-site']
        const mode = req.headers['sec-fetch-mode']
        const dest = req.headers['sec-fetch-dest']
        // only Studio's login cookie matters (jsreport-authentication's 'session')
        const session = req.cookies != null && req.cookies.session != null
        const otherSite = site === 'same-site' || site === 'cross-site'
        const fromAddress = origin === address.url
        const bounced = origin === 'null' && session && req.method !== 'GET' && req.method !== 'HEAD' && site !== 'same-origin'
        // a prefetch or prerender hint looks like a page load, but nobody opened the page
        const speculative = req.headers['sec-purpose'] != null || req.headers.purpose != null || String(req.headers['x-moz']).toLowerCase() === 'prefetch'
        const background = session && mode != null && ((speculative && site !== 'same-origin') || (otherSite && !(mode === 'navigate' && dest === 'document')))

        if (!editorFile && (fromAddress || bounced || background)) {
          return sendText(res, 403, 'Requests from another site with the Studio session are not accepted here (extensions.open-editors.address)')
        }

        next()
      })
    })
  }

  // after the login middleware (jsreport-authentication adds it at after-express-static-configure) and before
  // jsreport-assets' own /assets/office route (express-configure)
  reporter.on('express-before-odata', (app) => {
    app.get('/assets/office/:id/content', (req, res, next) => assetPreview(req, res, next))
  })

  reporter.on('express-configure', (app) => {
    configureFiles(app)

    app.get('/open-editors/editor/:kind', (req, res) => {
      const kind = req.params.kind

      if (kind !== 'docx' && kind !== 'xlsx') {
        return sendText(res, 404, 'Not found')
      }

      res.setHeader('Content-Type', 'text/html; charset=utf-8')
      res.setHeader('Cache-Control', 'no-store')
      res.setHeader('Referrer-Policy', 'no-referrer')
      res.setHeader('X-Content-Type-Options', 'nosniff')

      if (address == null || req.openEditorsListener !== true) {
        if (address != null) {
          // with an address, the editor runs only there: on Studio's address it would have Studio's origin
          return sendText(res, 404, 'Not found')
        }

        // the editor parses a document any Studio user may have uploaded: sandboxed it runs as an opaque origin, so
        // even a document that broke the editor could not act with the Studio session
        if (isSandboxed(options)) {
          res.setHeader('Content-Security-Policy', 'sandbox allow-scripts allow-downloads allow-modals')
        }
      } else {
        // its own origin on another site; no navigating the framing page away, no forms and no popups
        res.setHeader('Content-Security-Policy', 'sandbox allow-scripts allow-same-origin allow-downloads allow-modals')
      }

      res.end(editorPage(kind))
    })

    if (address != null && addressServer == null) {
      // the address's own listener: only the editor page and its files, nothing of Studio or the API
      addressServer = http.createServer((req, res) => {
        const url = req.url || ''

        if (!url.startsWith('/') || !PUBLIC_PATHS.some((prefix) => url.startsWith(prefix))) {
          return sendText(res, 404, 'Not found')
        }

        req.openEditorsListener = true
        app(req, res)
      })
      addressServer.on('error', (e) => reporter.logger.error(`extensions.open-editors.address: unable to listen on ${address.host}:${address.port}: ${e.message}`))
      addressServer.listen(address.port, address.host, () => {
        reporter.logger.info(`open-editors: the editor page is served at ${address.url} (plain http on ${address.host}:${address.port})`)
      })
    }
  })

  async function assetPreview (req, res, next) {
    let asset

    try {
      const assets = reporter.extensionsManager.extensions.find((e) => e.name === 'assets')

      if (assets == null) {
        return next()
      }

      const { readAsset } = require(path.join(assets.directory, 'lib', 'assetsShared'))
      asset = await readAsset(reporter, assets, { id: req.params.id, name: null, encoding: 'binary' }, req)
    } catch (e) {
      // not found, not allowed, ...: jsreport-assets' own route answers as it always has
      return next()
    }

    const kind = path.extname(asset.filename).slice(1).toLowerCase()
    const settings = kind === 'docx' || kind === 'xlsx' ? assetSettings(kind) : false

    if (settings === false || asset.buffer.length > maxBytes(options)) {
      return next()
    }

    const base = address != null ? address.url : (req.context.http != null ? String(req.context.http.baseUrl).replace(/\/$/, '') : '')

    res.setHeader('Content-Type', 'text/html; charset=utf-8')
    res.setHeader('Cache-Control', 'no-store')
    res.setHeader('X-Content-Type-Options', 'nosniff')
    // the wrapper runs no code from the document (it holds it as data), so it may run in Studio's origin, where
    // Studio's Save button asks it for the edited file
    res.end(wrapperPage({
      kind,
      editorUrl: `${base}/open-editors/editor/${kind}`,
      editorOrigin: editorOrigin(options, address, base),
      buffer: asset.buffer,
      fileName: asset.filename,
      settings: settings.editor,
      assetId: req.params.id,
      save: settings.save
    }))
  }

  function configureFiles (app) {
    app.use(['/docx-editor/', '/xlsx-editor/'], (req, res, next) => {
      // static and not secret: any origin may load them (the sandboxed editor page is an opaque origin)
      res.setHeader('Access-Control-Allow-Origin', '*')
      res.setHeader('Cross-Origin-Resource-Policy', 'cross-origin')
      next()
    })

    const docxSrc = path.dirname(require.resolve('open-docx-editor'))
    const docxDist = path.join(docxSrc, '..', 'dist')
    const fontsDir = path.join(docxSrc, 'fonts')
    // package.json isn't in open-xlsx-editor's exports, so dist/ is found from the main entry (src/index.js)
    const xlsxDist = path.join(path.dirname(require.resolve('open-xlsx-editor')), '..', 'dist')
    const bundles = {
      docx: { dir: docxDist, files: { 'open-docx-editor.js': 'application/javascript; charset=UTF-8', 'open-docx-editor.css': 'text/css; charset=UTF-8' } },
      xlsx: { dir: xlsxDist, files: { 'open-xlsx-editor.js': 'application/javascript; charset=UTF-8', 'open-xlsx-editor.css': 'text/css; charset=UTF-8' } }
    }

    // the stand-in fonts, for docx fonts.base = 'local' (no jsDelivr)
    app.get('/docx-editor/fonts/fonts.css', (req, res) => {
      res.setHeader('Content-Type', 'text/css; charset=UTF-8')
      res.sendFile(path.join(fontsDir, 'fonts.css'))
    })

    app.get('/docx-editor/fonts/files/:file', (req, res) => {
      const stem = woff2Stem(req.params.file)

      if (stem == null || !NAME.test(stem)) {
        return res.status(404).end()
      }

      res.setHeader('Content-Type', 'font/woff2')
      res.sendFile(path.join(fontsDir, 'files', req.params.file), (err) => {
        if (err && !res.headersSent) res.status(404).end()
      })
    })

    // the open-metric-fonts, for fonts.omf = 'local' (docx or xlsx, one shared folder):
    // <directory>/<version>/<package>/files/<file>.woff2
    const fontsOf = (kind) => isObject(options[kind]) && isObject(options[kind].fonts) ? options[kind].fonts : null
    const allFonts = [fontsOf('docx'), fontsOf('xlsx')].filter((f) => f != null)
    const localOmf = allFonts.some((f) => f.omf === 'local')
    const download = allFonts.map((f) => f.omfDownload).find((d) => d != null)

    if (!localOmf && download != null) {
      reporter.logger.warn("open-editors fonts: fonts.omfDownload is set but no fonts.omf is 'local', so nothing is downloaded or served")
    }

    if (localOmf) {
      const omfDownload = isObject(download) ? download : null
      const directory = path.resolve(reporter.options.rootDirectory, (omfDownload != null && omfDownload.directory) || 'docx-editor-fonts')
      const versionDir = omfFontsDirectory(directory)
      versionDir.catch((e) => reporter.logger.warn(`open-editors fonts: ${e.message}`))

      if (fontsOf('xlsx') != null && fontsOf('xlsx').omf === 'local') {
        // the folder is for open-docx-editor's open-metric-fonts release; the xlsx editor must want the same one
        sameOmfRelease().then((same) => {
          if (!same) reporter.logger.warn('open-editors fonts: open-xlsx-editor and open-docx-editor want different open-metric-fonts releases; xlsx may miss some fonts')
        }, (e) => reporter.logger.warn(`open-editors fonts: ${e.message}`))
      }

      app.get('/docx-editor/fonts/omf/:pkg/files/:file', async (req, res) => {
        const { pkg, file } = req.params
        const stem = woff2Stem(file)

        if (!NAME.test(pkg) || stem == null || !NAME.test(stem)) {
          return res.status(404).end()
        }

        let dir

        try {
          dir = await versionDir
        } catch (e) {
          return res.status(404).end()
        }

        res.setHeader('Content-Type', 'font/woff2')
        res.setHeader('Cache-Control', 'public, max-age=86400')
        res.sendFile(path.join(dir, pkg, 'files', file), (err) => {
          if (err && !res.headersSent) res.status(404).end()
        })
      })

      if (omfDownload != null) {
        // in the background: jsreport starts at once, and a font not downloaded yet falls back to the browser's
        ensureOmfFonts({ directory, families: omfDownload.families, logger: reporter.logger })
          .catch((e) => reporter.logger.warn(`open-editors fonts: download failed: ${e.message}`))
      }
    }

    for (const kind of ['docx', 'xlsx']) {
      const { dir, files } = bundles[kind]

      app.get(`/${kind}-editor/:file`, (req, res) => {
        const file = req.params.file

        if (!Object.prototype.hasOwnProperty.call(files, file)) {
          return res.status(404).end()
        }

        res.setHeader('Content-Type', files[file])
        res.sendFile(path.join(dir, file))
      })
    }
  }
}
