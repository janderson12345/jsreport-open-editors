// Studio: a Save button for .docx / .xlsx assets shown in the editor (the asset preview, also on a docx template's
// tab). The preview frame holds the wrapper page (same origin as Studio), which asks the editor for the edited file.

import React, { Component } from 'react'
import Studio from 'jsreport-studio'

const OFFICE = /\.(docx|xlsx)$/i

// the asset whose preview the active tab shows: the asset itself, or a docx / xlsx template's template asset
function assetOf (entity) {
  if (entity == null) {
    return null
  }

  if (entity.__entitySet === 'assets') {
    return OFFICE.test(entity.name || '') ? entity : null
  }

  if (entity.__entitySet === 'templates') {
    const ref = (entity.recipe === 'docx' && entity.docx) || (entity.recipe === 'xlsx' && entity.xlsx) || null
    const asset = ref != null && ref.templateAssetShortid != null ? Studio.getEntityByShortid(ref.templateAssetShortid, false) : null

    return asset != null && OFFICE.test(asset.name || '') ? asset : null
  }

  return null
}

// the wrapper page's openEditors in `frame` when it is this extension's preview of an asset, else null. Other frames
// on Studio's origin (an HTML report's preview, a script's output) could set window.openEditors themselves, so the
// frame's own address must be the asset preview route of that very asset
function wrapperIn (frame) {
  let editors = null
  let pathname = null

  try {
    editors = frame.contentWindow != null ? frame.contentWindow.openEditors : null
    pathname = frame.contentWindow.location.pathname
  } catch (e) {
    // another origin: not one of ours
    return null
  }

  if (editors == null || typeof editors.assetId !== 'string' || editors.assetId === '' ||
    !pathname.endsWith(`/assets/office/${encodeURIComponent(editors.assetId)}/content`)) {
    return null
  }

  return editors
}

// the visible editor preview of that asset, or null
function editorFor (asset) {
  for (const frame of document.querySelectorAll('iframe')) {
    const editors = wrapperIn(frame)

    if (editors != null && editors.assetId === asset._id && frame.offsetParent != null) {
      return editors
    }
  }

  return null
}

function toBase64 (bytes) {
  let binary = ''

  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000))
  }

  return btoa(binary)
}

// one save at a time; the toolbar buttons re-render when it starts and ends
let saving = false
const savingListeners = new Set()

function setSaving (value) {
  saving = value
  savingListeners.forEach((fn) => fn())
}

// writes `bytes` (the file from the editor's Save) into `asset`; throws with a message the editor shows
async function storeAsset (asset, bytes) {
  const content = toBase64(bytes)

  // the same as jsreport-assets' Upload button does for an existing asset
  if (Studio.workspaces) {
    Studio.updateEntity({ name: asset.name, content })
    await Studio.workspaces.save()
  } else {
    await Studio.api.patch(`/odata/assets(${asset._id})`, { data: { content } })
    Studio.loadEntity(asset._id, true)
  }
}

// the editor's Save (File > Save, its Save button, Ctrl+S, or the Save edits button below): the wrapper page of an
// asset preview sends the file; Studio stores it in that asset and answers, so the editor marks it saved or shows
// the error
window.addEventListener('message', async (event) => {
  const msg = event.data

  if (event.origin !== window.location.origin || msg == null || msg.type !== 'open-editors-save-file' || typeof msg.id !== 'string') {
    return
  }

  // only from a visible preview frame of that asset (the wrapper, same origin), never from any other window
  const frame = [...document.querySelectorAll('iframe')].find((f) => f.contentWindow === event.source)
  const editors = frame != null && frame.offsetParent != null ? wrapperIn(frame) : null

  if (editors == null || editors.assetId !== msg.assetId) {
    return
  }

  const answer = (ok, error) => event.source.postMessage({ type: 'open-editors-save-result', id: msg.id, ok, error }, window.location.origin)
  const asset = Studio.getEntityById(editors.assetId, false)

  if (editors.save !== true || asset == null || !OFFICE.test(asset.name || '')) {
    return answer(false, 'Saving from the editor is turned off for this file.')
  }

  if (!(msg.bytes instanceof Uint8Array) || msg.bytes.length === 0) {
    return answer(false, 'The editor sent no file, so the asset was not changed.')
  }

  if (saving) {
    return answer(false, 'Another save is still running. Try again in a moment.')
  }

  setSaving(true)

  try {
    await storeAsset(asset, msg.bytes)
    answer(true)
  } catch (e) {
    answer(false, 'The asset could not be saved: ' + (e && e.message ? e.message : e))
  } finally {
    setSaving(false)
  }
})

class SaveEditsButton extends Component {
  constructor (props) {
    super(props)
    this.update = () => this.forceUpdate()
  }

  componentDidMount () {
    savingListeners.add(this.update)
  }

  componentWillUnmount () {
    savingListeners.delete(this.update)
  }

  async save (asset) {
    const editors = editorFor(asset)

    if (editors == null) {
      alert('Open the preview of ' + asset.name + ' first, then save the edits made there.')
      return
    }

    if (editors.save !== true) {
      alert('Saving from the editor is turned off for this file type.')
      return
    }

    // the editor's own Save: it sends the file (see the message listener above), shows Saving... and any error
    const reply = await editors.ask('request-save', 130000)

    if (reply == null) {
      alert('The editor did not answer, so the asset was not changed.')
    } else if (reply.error === 'not-open') {
      alert('The file is not open in the editor yet, so there is nothing to save. Wait for it to load and try again.')
    }
  }

  render () {
    const tab = this.props.tab
    const asset = tab != null ? assetOf(tab.entity) : null
    const enabled = Studio.extensions['open-editors'] != null ? Studio.extensions['open-editors'].options : {}

    if (asset == null || enabled[asset.name.split('.').pop().toLowerCase()] !== true) {
      return null
    }

    return (
      <div
        className={`toolbar-button ${saving ? 'disabled' : ''}`}
        onClick={() => { if (!saving) this.save(asset) }}
        title={'Save the edits made in the preview to ' + asset.name + ' (the same as Save in the editor, or Ctrl+S there)'}
      >
        <i className='fa fa-floppy-o' />{saving ? 'Saving..' : 'Save edits'}
      </div>
    )
  }
}

Studio.addToolbarComponent(SaveEditsButton)
