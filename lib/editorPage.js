// The editor page: open-docx-editor or open-xlsx-editor, served by the jsreport server at
// /open-editors/editor/docx and /open-editors/editor/xlsx (see main.js).
//
// The page is the same for every document and holds none: the page that frames it (the wrapper, see wrapperPage.js)
// sends the file with a message. It is served sandboxed (an opaque origin) or from office previews' own address, so a
// document that broke the editor could not act with the Studio session.
//
// Messages, only from and to the framing page (window.parent):
//   page -> parent  { type: 'open-editors-ready' }                         the script runs, send the file
//   parent -> page  { type: 'open-editors', action: 'load', bytes, fileName, settings, download }   once
//   parent -> page  { type: 'open-editors', id, action: 'save' | 'saved' | 'dirty' }
//   page -> parent  { type: 'open-editors-reply', id, ok, bytes?, dirty?, error? }
//   page -> parent  { type: 'open-editors-link', url }                     a link clicked in the document

const { escapeHtml, scriptJson } = require('./editorShared')

const KINDS = {
  docx: {
    title: 'Document',
    script: '/docx-editor/open-docx-editor.js',
    css: '/docx-editor/open-docx-editor.css',
    fonts: '/docx-editor/fonts/',
    omf: '/docx-editor/fonts/omf/',
    mount: 'mountDocxEditor',
    noun: 'document',
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  },
  xlsx: {
    title: 'Workbook',
    script: '/xlsx-editor/open-xlsx-editor.js',
    css: '/xlsx-editor/open-xlsx-editor.css',
    fonts: null,
    omf: null,
    mount: 'mountXlsxEditor',
    noun: 'workbook',
    contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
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
  body { display: flex; flex-direction: column; }
  #bar { flex: none; display: none; justify-content: flex-end; padding: 4px 8px; background: #f3f3f3;
    border-bottom: 1px solid #ddd; font: 13px sans-serif; }
  #bar button { font: inherit; padding: 3px 10px; cursor: pointer; }
  #editor { flex: 1; min-height: 0; }
  #editor.message { padding: 16px; font: 14px sans-serif; }
</style>
</head>
<body>
<div id="bar"><button id="download" type="button" disabled>Download edited .${kind}</button></div>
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

  const toParent = (data) => window.parent.postMessage(data, parentOrigin == null || parentOrigin === 'null' ? '*' : parentOrigin)

  // the page may not open windows itself (on the preview address it can't, sandboxed they stay sandboxed): links go
  // to the framing page, which asks the user first
  window.open = (url) => {
    if (parentOrigin != null) toParent({ type: 'open-editors-link', url: String(url) })
    return null
  }

  function fail (e) {
    ready = false
    window.openEditor = null
    if (editor != null) editor.destroy()
    editor = null
    host.className = 'message'
    host.style.color = '#a00'
    host.textContent = 'The ' + info.noun + ' could not be opened in the editor: ' + (e && e.message ? e.message : e)
  }

  async function load (msg) {
    fileName = typeof msg.fileName === 'string' && msg.fileName !== '' ? msg.fileName : fileName
    const settings = { ...(msg.settings || {}) }

    if (kind === 'docx') {
      // the editor is tied to this one document: File > New and Open would replace it, and Studio's Save would then
      // write an unrelated document into the asset
      settings.features = { ...settings.features, newDocument: false, openFile: false }

      if (settings.fonts != null) {
        settings.fonts = { ...settings.fonts }
        // the stand-in fonts and the open-metric-fonts served by this jsreport server, instead of jsDelivr
        if (settings.fonts.base === 'local') settings.fonts.base = base + info.fonts
        if (settings.fonts.omf === 'local') settings.fonts.omf = base + info.omf
      }
    }

    try {
      const mod = await import(base + info.script)
      const css = document.createElement('link')
      css.rel = 'stylesheet'
      css.href = base + info.css
      document.head.appendChild(css)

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

    if (msg.download === true) {
      const bar = document.getElementById('bar')
      const button = document.getElementById('download')
      bar.style.display = 'flex'
      button.disabled = false
      button.addEventListener('click', () => {
        const blob = new Blob([editor.save()], { type: info.contentType })
        const a = document.createElement('a')
        a.href = URL.createObjectURL(blob)
        a.download = fileName
        document.body.appendChild(a)
        a.click()
        a.remove()
        setTimeout(() => URL.revokeObjectURL(a.href), 10000)
        dirty = false
      })
    }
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

    const reply = (data) => toParent({ type: 'open-editors-reply', id: msg.id, ...data })

    if (!ready) {
      // until the document is open the editor holds an empty one, which must never be saved over the real file
      return reply({ ok: false, error: 'not-open' })
    }

    if (msg.action === 'save') {
      const bytes = editor.save()
      reply({ ok: bytes != null && bytes.length > 0, bytes })
    } else if (msg.action === 'saved') {
      dirty = false
      if (typeof editor.markSaved === 'function') editor.markSaved()
      reply({ ok: true })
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
