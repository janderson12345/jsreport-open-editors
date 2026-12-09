// The page a docx / xlsx preview returns (report previews and asset previews): it holds the file as data and frames
// the editor page (editorPage.js) served by the jsreport server, then hands it the file with a message.
//
// The wrapper itself runs no code from the document, so it may run in Studio's origin (Studio shows report previews
// as blob: pages of its own, asset previews from its own address). The editor that parses the document runs in the
// framed page, which the server serves sandboxed or from another address.
//
// Studio's Save button asks the wrapper (same origin) for the edited file: window.openEditors.ask('save').

const crypto = require('crypto')
const { escapeHtml, scriptJson } = require('./editorShared')

// the origin the editor page may be framed from: its own when the URL is absolute
function frameSource (editorUrl) {
  try {
    return new URL(editorUrl).origin
  } catch (e) {
    return "'self'"
  }
}

// editorUrl: the editor page's absolute address. editorOrigin: the origin its messages come from: its address, or
// 'null' when it is sandboxed (opaque: messages to it can't name one); null when not known
// assetId / save: an asset preview in Studio, whose Save button stores the edited file (save: false hides it)
module.exports = function wrapperPage ({ kind, editorUrl, editorOrigin = null, buffer, fileName, settings, assetId = null, save = false }) {
  const config = { kind, editorUrl, editorOrigin, fileName, settings, assetId, save: save === true }
  // the page runs only its own script and frames only the editor, also as a blob: page (a <meta> policy applies there)
  const nonce = crypto.randomBytes(16).toString('base64')
  const policy = `default-src 'none'; script-src 'nonce-${nonce}'; style-src 'unsafe-inline'; frame-src ${frameSource(editorUrl)}; base-uri 'none'; form-action 'none'`

  return `<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="${escapeHtml(policy)}">
<meta name="jsreport-open-editors" content="${escapeHtml(kind)}">
<title>${escapeHtml(fileName)}</title>
<style>
  html, body { margin: 0; height: 100%; overflow: hidden; }
  iframe { border: 0; width: 100%; height: 100%; display: block; }
</style>
</head>
<body>
<script nonce="${nonce}">
  (function () {
    var config = ${scriptJson(config)}
    var fileBase64 = ${scriptJson(buffer.toString('base64'))}
    var target = config.editorOrigin != null && config.editorOrigin !== 'null' ? config.editorOrigin : '*'
    var frame = document.createElement('iframe')
    var loaded = false
    var pending = {}

    frame.src = config.editorUrl
    // the ribbon's Copy writes to the clipboard (only where Studio's own frame allows it too)
    frame.setAttribute('allow', 'clipboard-write')
    frame.title = config.fileName
    document.body.appendChild(frame)

    function bytes () {
      var bin = atob(fileBase64)
      var out = new Uint8Array(bin.length)
      for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i)
      return out
    }

    // a link clicked in the document: opened in a new tab after the user agrees, never one on this server or the
    // preview address (an uploaded HTML asset there would run with the Studio session)
    function openLink (value) {
      var url
      try { url = new URL(value) } catch (e) { return }
      var own = location.protocol === 'blob:' ? new URL(location.href.slice(5)).origin : location.origin
      if ((url.protocol !== 'http:' && url.protocol !== 'https:') || url.origin === own || url.origin === new URL(config.editorUrl).origin) return
      if (window.confirm('Open this link from the document in a new tab?\\n\\n' + url.href)) {
        window.open(url.href, '_blank', 'noopener,noreferrer')
      }
    }

    window.addEventListener('message', function (event) {
      var msg = event.data
      if (msg == null) return

      // Studio's answer to a save of this asset: passed on to the editor
      if (event.source === window.parent && event.source !== window && event.origin === location.origin) {
        if (msg.type === 'open-editors-save-result' && typeof msg.id === 'string') {
          frame.contentWindow.postMessage({ type: 'open-editors', action: 'save-result', id: msg.id, ok: msg.ok === true, error: typeof msg.error === 'string' ? msg.error : undefined }, target)
        }
        return
      }

      if (event.source !== frame.contentWindow) return
      if (config.editorOrigin != null && event.origin !== config.editorOrigin) return

      if (msg.type === 'open-editors-ready' && !loaded) {
        loaded = true
        var data = bytes()
        frame.contentWindow.postMessage({
          type: 'open-editors',
          action: 'load',
          bytes: data,
          fileName: config.fileName,
          settings: config.settings,
          save: config.save && config.assetId != null
        }, target, [data.buffer])
      } else if (msg.type === 'open-editors-save-file' && typeof msg.id === 'string') {
        // the editor's Save in an asset preview: Studio (same origin, the page framing this one) stores the file in
        // the asset and answers with open-editors-save-result
        if (config.save && config.assetId != null && window.parent !== window && msg.bytes instanceof Uint8Array) {
          window.parent.postMessage({ type: 'open-editors-save-file', assetId: config.assetId, id: msg.id, bytes: msg.bytes }, location.origin)
        } else {
          frame.contentWindow.postMessage({ type: 'open-editors', action: 'save-result', id: msg.id, ok: false, error: 'Saving is turned off here' }, target)
        }
      } else if (msg.type === 'open-editors-link') {
        openLink(msg.url)
      } else if (msg.type === 'open-editors-reply' && pending[msg.id] != null) {
        pending[msg.id](msg)
      }
    })

    // asks the editor: 'request-save' (its own Save, which sends the file to Studio) or 'dirty' (unsaved edits?);
    // resolves to its reply, or null when it doesn't answer
    window.openEditors = {
      kind: config.kind,
      assetId: config.assetId,
      fileName: config.fileName,
      save: config.save,
      ask: function (action, timeoutMs) {
        var id = Date.now() + '-' + Math.random().toString(36).slice(2)
        return new Promise(function (resolve) {
          var timer = setTimeout(function () { delete pending[id]; resolve(null) }, timeoutMs || 30000)
          pending[id] = function (reply) { clearTimeout(timer); delete pending[id]; resolve(reply) }
          frame.contentWindow.postMessage({ type: 'open-editors', id: id, action: action }, target)
        })
      }
    }
  })()
</script>
</body>
</html>`
}
