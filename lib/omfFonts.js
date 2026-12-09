/* global AbortSignal */
// Downloads open-metric-fonts families for the editors, so they load them from jsreport instead of jsDelivr
// (extensions.open-editors.docx or .xlsx fonts: { omf: 'local', omfDownload: { families, directory } }).
//
// Each family package comes from the open-metric-fonts GitHub release that matches the installed open-docx-editor
// (its OMF_VERSION; open-xlsx-editor's must be the same, main.js checks). The release's SHA256SUMS.txt is checked
// against a SHA-256 pinned here, and every package zip against that list, before anything is written. Only the package's web WOFF2 files and its licence are kept, as
// <directory>/<version>/<package>/files/<file>.woff2, the layout the editor asks for.

const fs = require('fs')
const path = require('path')
const crypto = require('crypto')
const { pathToFileURL } = require('url')
const yauzl = require('yauzl')
const axios = require('axios')

const RELEASES = 'https://github.com/open-metric-fonts/open-metric-fonts/releases/download'
// SHA-256 of each release's SHA256SUMS.txt; a version not listed here is refused
const PINNED_SUMS = {
  '1.2.0': 'fbc88d4c8969832f666026289159287dfc1f624ed85e5943a63c3fd5d4bc2f48'
}
const SLUG = /^[a-z0-9-]+$/
const HEX64 = /^[0-9a-f]{64}$/
const MAX_SUMS_BYTES = 1024 * 1024
const MAX_ZIP_BYTES = 64 * 1024 * 1024
const MAX_UNZIPPED_BYTES = 64 * 1024 * 1024
const PARALLEL = 4
// a download that takes longer is given up (a stalled connection would otherwise hold its worker forever)
const DOWNLOAD_TIMEOUT_MS = 2 * 60 * 1000

const sha256 = (buffer) => crypto.createHash('sha256').update(buffer).digest('hex')

// the families open-docx-editor knows: { 'Segoe UI': ['lagoon', ...], ... } and the release they come from
async function loadOmfMap () {
  const srcDir = path.dirname(require.resolve('open-docx-editor'))
  const omf = await import(pathToFileURL(path.join(srcDir, 'fonts', 'omf.js')).href)
  return { version: omf.OMF_VERSION, families: omf.OMF }
}

// 'all', or Microsoft family names (any case) or package names -> package names
function packagesFor (families, omf, logger) {
  const all = new Set(Object.values(omf).map((family) => family[0]))

  if (families == null || families === 'all') {
    return [...all]
  }

  const byName = new Map(Object.keys(omf).map((name) => [name.toLowerCase(), omf[name][0]]))
  const packages = new Set()

  for (const name of Array.isArray(families) ? families : [families]) {
    const key = String(name).toLowerCase()

    if (byName.has(key)) {
      packages.add(byName.get(key))
    } else if (all.has(key)) {
      packages.add(key)
    } else {
      logger.warn(`open-editors fonts: no open-metric-fonts stand-in for "${name}", skipped`)
    }
  }

  return [...packages]
}

// axios, as the rest of jsreport: it goes through HTTP_PROXY / HTTPS_PROXY / NO_PROXY when they are set
async function download (url, maxBytes) {
  let res

  try {
    res = await axios.get(url, {
      responseType: 'arraybuffer',
      maxContentLength: maxBytes,
      maxRedirects: 5,
      timeout: DOWNLOAD_TIMEOUT_MS,
      signal: AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS)
    })
  } catch (e) {
    if (e.response != null) {
      throw new Error(`${url}: HTTP ${e.response.status}`)
    }

    throw new Error(`${url}: ${/maxContentLength/.test(e.message) ? `larger than ${maxBytes} bytes` : e.message}`)
  }

  return Buffer.from(res.data)
}

// "<sha256>  <file>" lines -> Map(file -> sha256)
function parseSums (text) {
  const sums = new Map()

  for (const line of text.split('\n')) {
    const [hash, name] = line.trim().split(/ +/)

    if (hash != null && name != null && HEX64.test(hash)) {
      sums.set(name.startsWith('*') ? name.slice(1) : name, hash)
    }
  }

  return sums
}

// the package's web WOFF2 files and licence from its release zip: [{ target, data }] with safe relative targets
function readPackageZip (buffer, pkg) {
  const prefix = `${pkg}/web/`

  return new Promise((resolve, reject) => {
    yauzl.fromBuffer(buffer, { lazyEntries: true }, (err, zip) => {
      if (err) { return reject(err) }

      const files = []
      let unzipped = 0

      zip.on('error', reject)
      zip.on('end', () => resolve(files))
      zip.on('entry', (entry) => {
        const name = entry.fileName
        let target = null

        if (name === `${prefix}LICENSE`) {
          target = 'LICENSE'
        } else if (name.startsWith(`${prefix}files/`) && name.endsWith('.woff2')) {
          const stem = name.slice(`${prefix}files/`.length, -'.woff2'.length)

          if (SLUG.test(stem)) {
            target = `files/${stem}.woff2`
          }
        }

        unzipped += target != null ? entry.uncompressedSize : 0

        if (target == null) {
          return zip.readEntry()
        }

        if (unzipped > MAX_UNZIPPED_BYTES) {
          zip.close()
          return reject(new Error(`${pkg}: unpacks to more than ${MAX_UNZIPPED_BYTES} bytes`))
        }

        zip.openReadStream(entry, (err, stream) => {
          if (err) { return reject(err) }

          const chunks = []
          stream.on('data', (chunk) => chunks.push(chunk))
          stream.on('error', reject)
          stream.on('end', () => {
            files.push({ target, data: Buffer.concat(chunks) })
            zip.readEntry()
          })
        })
      })

      zip.readEntry()
    })
  })
}

// writes the package next to its final place, then moves it in, so a half-written package is never served;
// the temporary folder is always removed, and a package another jsreport process sharing the folder has just
// installed is kept as it is
async function installPackage (versionDir, pkg, zipBuffer) {
  const files = await readPackageZip(zipBuffer, pkg)

  if (!files.some((f) => f.target.startsWith('files/'))) {
    throw new Error(`${pkg}: no web fonts in its release zip`)
  }

  const finalDir = path.join(versionDir, pkg)
  const installed = () => fs.existsSync(path.join(finalDir, 'files'))
  const tmpDir = path.join(versionDir, `.${pkg}-${process.pid}-${Date.now()}`)

  try {
    await fs.promises.mkdir(path.join(tmpDir, 'files'), { recursive: true })

    for (const { target, data } of files) {
      await fs.promises.writeFile(path.join(tmpDir, target), data)
    }

    if (installed()) {
      return
    }

    // a folder without files/ is a broken earlier install
    await fs.promises.rm(finalDir, { recursive: true, force: true })

    try {
      await fs.promises.rename(tmpDir, finalDir)
    } catch (e) {
      if (!installed()) {
        throw e
      }
    }
  } finally {
    await fs.promises.rm(tmpDir, { recursive: true, force: true })
  }
}

// the folder the fonts are served from: <directory>/<version>
async function omfFontsDirectory (directory) {
  const { version } = await loadOmfMap()
  return path.join(directory, version)
}

// downloads the families not there yet; resolves to the folder the fonts are served from
// (releases and pinnedSums are for tests)
async function ensureOmfFonts ({ directory, families, logger, releases = RELEASES, pinnedSums = PINNED_SUMS }) {
  const { version, families: omf } = await loadOmfMap()
  const versionDir = path.join(directory, version)
  const wanted = packagesFor(families, omf, logger)
  const missing = wanted.filter((pkg) => SLUG.test(pkg) && !fs.existsSync(path.join(versionDir, pkg, 'files')))

  if (missing.length === 0) {
    logger.info(`open-editors fonts: ${wanted.length} open-metric-fonts ${version} families ready in ${versionDir}`)
    return versionDir
  }

  if (pinnedSums[version] == null) {
    throw new Error(`open-metric-fonts ${version} has no pinned checksum in jsreport-open-editors; not downloading it`)
  }

  logger.info(`open-editors fonts: downloading ${missing.length} open-metric-fonts ${version} families to ${versionDir}`)

  const sumsBuffer = await download(`${releases}/v${version}/SHA256SUMS.txt`, MAX_SUMS_BYTES)

  if (sha256(sumsBuffer) !== pinnedSums[version]) {
    throw new Error(`open-metric-fonts ${version} SHA256SUMS.txt does not match its pinned checksum; not downloading`)
  }

  const sums = parseSums(sumsBuffer.toString('utf8'))
  await fs.promises.mkdir(versionDir, { recursive: true })

  let failed = 0
  const queue = [...missing]

  const worker = async () => {
    while (queue.length > 0) {
      const pkg = queue.shift()
      const zipName = `${pkg}-${version}.zip`

      try {
        if (!sums.has(zipName)) {
          throw new Error(`${zipName} is not in the release's checksums`)
        }

        const zipBuffer = await download(`${releases}/v${version}/${zipName}`, MAX_ZIP_BYTES)

        if (sha256(zipBuffer) !== sums.get(zipName)) {
          throw new Error(`${zipName} does not match its checksum`)
        }

        await installPackage(versionDir, pkg, zipBuffer)
      } catch (e) {
        failed++
        logger.warn(`open-editors fonts: ${pkg} not installed: ${e.message}`)
      }
    }
  }

  await Promise.all(Array.from({ length: PARALLEL }, worker))

  logger.info(`open-editors fonts: ${missing.length - failed} of ${missing.length} open-metric-fonts families downloaded`)
  return versionDir
}

module.exports = { ensureOmfFonts, omfFontsDirectory, packagesFor, parseSums, readPackageZip }
