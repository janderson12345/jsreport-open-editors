// The editor page: open-docx-editor or open-xlsx-editor, served by the jsreport server at
// /open-editors/editor/docx and /open-editors/editor/xlsx (see main.js).
//
// The page is the same for every document and holds none: the page that frames it (the wrapper, see wrapperPage.js)
// sends the file with a message. It is served sandboxed (an opaque origin) or from the editors' own address, so a
// document that broke the editor could not act with the Studio session.
//
// Messages, only from and to the framing page (window.parent):
//   page -> parent  { type: 'open-editors-ready' }                         the script runs, send the file
//   parent -> page  { type: 'open-editors', action: 'load', bytes, fileName, settings, save }   once
//   parent -> page  { type: 'open-editors', id, action: 'request-save' | 'dirty' }
//   page -> parent  { type: 'open-editors-reply', id, ok, saved?, dirty?, error? }
//   page -> parent  { type: 'open-editors-link', url }                     a link clicked in the document
//   page -> parent  { type: 'open-editors-save-file', id, bytes }         the editor's Save (asset previews)
//   parent -> page  { type: 'open-editors', action: 'save-result', id, ok, error? }   its outcome

const { escapeHtml, scriptJson } = require('./editorShared')

const KINDS = {
  docx: {
    title: 'Document',
    script: '/docx-editor/open-docx-editor.js',
    css: '/docx-editor/open-docx-editor.css',
    fonts: '/docx-editor/fonts/',
    omf: '/docx-editor/fonts/omf/',
    mount: 'mountDocxEditor',
    noun: 'document'
  },
  xlsx: {
    title: 'Workbook',
    script: '/xlsx-editor/open-xlsx-editor.js',
    css: '/xlsx-editor/open-xlsx-editor.css',
    fonts: null,
    // the stand-in fonts open-docx-editor ships (Carlito, Caladea, Liberation), served by jsreport: the xlsx editor
    // draws them by name in place of Calibri, Cambria, Arial... when the computer lacks those
    standIns: '/docx-editor/fonts/fonts.css',
    omf: '/docx-editor/fonts/omf/',
    mount: 'mountXlsxEditor',
    noun: 'workbook'
  }
}

module.exports = function editorPage (kind) {
  const info = KINDS[kind]

  if (info == null) {
    throw new Error(`Unsupported editor "${kind}"`)
  }

  return `<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<title>${escapeHtml(info.title)}</title>
<style>
  html, body { margin: 0; height: 100%; }
  #editor { height: 100%; box-sizing: border-box; }
  #editor.message { padding: 16px; font: 14px sans-serif; }
</style>
</head>
<body>
<div id="editor" class="message">Loading…</div>
<script type="module">
  const info = ${scriptJson(info)}
  const kind = ${scriptJson(kind)}
  const host = document.getElementById('editor')
  // the jsreport server's address: this page's own, up to /open-editors/ (behind a proxy with a path prefix too)
  const base = location.origin + location.pathname.slice(0, location.pathname.indexOf('/open-editors/'))

  let editor = null
  let ready = false
  let dirty = false
  let parentOrigin = null
  let fileName = 'document.' + kind
  // an asset preview whose edits Studio may save: the editor's own Save (File > Save, its Save button, Ctrl+S) hands
  // the file to onSaveFile, which sends it up to Studio. The editors' onSave hooks stay as they are: they drive docx
  // Create a Copy and xlsx Save As, which make a new file
  let canSave = false
  const saves = {}
  let saveCount = 0

  // resolves true once the file is open in the editor, false if it can't be opened (load sets it)
  let opened = null

  // onSaveFile: resolves once Studio has stored the file, rejects with its error (the editor shows it)
  async function saveFile (bytes) {
    // until the file is open the editor may still hold the empty document it starts with, which must never be saved
    // over the asset. The docx editor shows the file a moment before its open() finishes (longer in a background tab),
    // so a Save pressed then waits for it and saves the file as it is once open
    if (!ready) {
      const open = opened == null ? false : await Promise.race([opened, new Promise((resolve) => setTimeout(() => resolve(false), 60000))])

      if (!open || !ready) {
        throw new Error('the file did not finish opening, so nothing was saved')
      }

      bytes = editor.save()
    }

    if (bytes == null || bytes.length === 0) {
      throw new Error('the editor returned no file, so nothing was saved')
    }

    const id = String(++saveCount)
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => { delete saves[id]; reject(new Error('jsreport did not answer, so the file may not be saved')) }, 120000)
      saves[id] = (ok, error) => {
        clearTimeout(timer)
        delete saves[id]
        if (ok) resolve()
        else reject(new Error(typeof error === 'string' && error !== '' ? error : 'The file could not be saved'))
      }
      toParent({ type: 'open-editors-save-file', id, bytes: bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes) })
    })
  }

  const toParent = (data) => window.parent.postMessage(data, parentOrigin == null || parentOrigin === 'null' ? '*' : parentOrigin)

  // the page may not open windows itself (on the preview address it can't, sandboxed they stay sandboxed): links go
  // to the framing page, which asks the user first
  window.open = (url) => {
    if (parentOrigin != null) toParent({ type: 'open-editors-link', url: String(url) })
    return null
  }

  function fail (e) {
    ready = false
    markOpened(false)
    window.openEditor = null
    if (editor != null) editor.destroy()
    editor = null
    host.className = 'message'
    host.style.color = '#a00'
    host.textContent = 'The ' + info.noun + ' could not be opened in the editor: ' + (e && e.message ? e.message : e)
  }

  let markOpened = () => {}

  async function load (msg) {
    opened = new Promise((resolve) => { markOpened = resolve })
    fileName = typeof msg.fileName === 'string' && msg.fileName !== '' ? msg.fileName : fileName
    canSave = msg.save === true
    const settings = { ...(msg.settings || {}) }

    if (canSave) {
      settings.onSaveFile = (bytes) => saveFile(bytes)
    }

    if (kind === 'docx') {
      // the editor is tied to this one document: File > New and Open would replace it, and Studio's Save would then
      // write an unrelated document into the asset
      settings.features = { ...settings.features, newDocument: false, openFile: false }
    }

    if (settings.fonts != null) {
      settings.fonts = { ...settings.fonts }
      // the stand-in fonts (docx) and the open-metric-fonts (both) served by this jsreport server, not jsDelivr
      if (settings.fonts.base === 'local' && info.fonts != null) settings.fonts.base = base + info.fonts
      if (settings.fonts.omf === 'local') settings.fonts.omf = base + info.omf
    }

    // xlsx: the stand-ins as @font-face rules of this page (the browser fetches a file only when a cell uses it); the
    // editor itself has no such setting
    const standIns = kind === 'xlsx' && settings.fonts != null && settings.fonts.base === 'local' && info.standIns != null
    if (kind === 'xlsx' && settings.fonts != null) delete settings.fonts.base

    try {
      const mod = await import(base + info.script)
      const css = document.createElement('link')
      css.rel = 'stylesheet'
      css.href = base + info.css
      document.head.appendChild(css)

      if (standIns) {
        const faces = document.createElement('link')
        faces.rel = 'stylesheet'
        faces.href = base + info.standIns
        // the rules in place before the workbook is measured; a failed load only leaves the browser's fallback
        await new Promise((resolve) => { faces.onload = resolve; faces.onerror = resolve; document.head.appendChild(faces) })
      }

      host.className = ''
      host.textContent = ''
      editor = mod[info.mount](host, { ...settings, fileName, onChange: () => { if (ready) dirty = true } })

      const bytes = msg.bytes instanceof Uint8Array ? msg.bytes : new Uint8Array(msg.bytes)
      // an xlsx saved with a password asks for it: null when cancelled or wrong
      const opened = await editor.open(bytes, fileName)

      if (kind === 'xlsx' && opened === null) {
        throw new Error('it is saved with a password, and none or a wrong one was given')
      }
    } catch (e) {
      fail(e)
      return
    }

    ready = true
    dirty = false
    window.openEditor = editor
    markOpened(true)
  }

  window.addEventListener('message', (event) => {
    const msg = event.data

    if (event.source !== window.parent || msg == null || msg.type !== 'open-editors') {
      return
    }

    if (msg.action === 'load') {
      // one document per page: the first page to send one is the one this page answers from now on
      if (parentOrigin != null) return
      parentOrigin = event.origin
      load(msg)
      return
    }

    if (parentOrigin == null || event.origin !== parentOrigin) {
      return
    }

    if (msg.action === 'save-result') {
      if (typeof msg.id === 'string' && Object.hasOwn(saves, msg.id)) saves[msg.id](msg.ok === true, msg.error)
      return
    }

    const reply = (data) => toParent({ type: 'open-editors-reply', id: msg.id, ...data })

    if (!ready) {
      // until the document is open the editor holds an empty one, which must never be saved over the real file
      return reply({ ok: false, error: 'not-open' })
    }

    if (msg.action === 'request-save') {
      // Studio's Save edits button: the editor's own Save, so it shows Saving..., marks the file saved, or shows the
      // error; false when Save is off
      editor.requestSave().then(
        (saved) => { if (saved) dirty = false; reply({ ok: true, saved: saved === true }) },
        (e) => reply({ ok: false, error: 'save-failed', message: e && e.message ? e.message : String(e) })
      )
    } else if (msg.action === 'dirty') {
      reply({ ok: true, dirty: dirty || editor.dirty === true })
    } else {
      reply({ ok: false, error: 'unknown-action' })
    }
  })

  window.addEventListener('pagehide', () => {
    window.openEditor = null
    if (editor != null) editor.destroy()
  })

  // '*': the page has nothing to give away yet; it only says it is listening
  window.parent.postMessage({ type: 'open-editors-ready' }, '*')
</script>
</body>
</html>`
}

module.exports.KINDS = KINDS
