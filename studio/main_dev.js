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

// the visible editor preview of that asset, or null
function editorFor (asset) {
  for (const frame of document.querySelectorAll('iframe')) {
    let editors = null

    try {
      editors = frame.contentWindow != null ? frame.contentWindow.openEditors : null
    } catch (e) {
      // another origin: not one of ours
    }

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

class SaveEditsButton extends Component {
  constructor (props) {
    super(props)
    this.state = { saving: false }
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

    this.setState({ saving: true })

    try {
      // the editor answers 'save' only once the document is open: until then it holds an empty one, which must never
      // be saved over the asset
      const reply = await editors.ask('save')

      if (reply == null || reply.ok !== true || reply.bytes == null || reply.bytes.length === 0) {
        alert(reply != null && reply.error === 'not-open'
          ? 'The file is not open in the editor yet, so there is nothing to save. Wait for it to load and try again.'
          : 'The editor did not return the file, so the asset was not changed.')
        return
      }

      const content = toBase64(reply.bytes)

      // the same as jsreport-assets' Upload button does for an existing asset
      if (Studio.workspaces) {
        Studio.updateEntity({ name: asset.name, content })
        await Studio.workspaces.save()
        await editors.ask('saved', 3000)
      } else {
        await Studio.api.patch(`/odata/assets(${asset._id})`, { data: { content } })
        await editors.ask('saved', 3000)
        Studio.loadEntity(asset._id, true)
      }
    } catch (e) {
      alert('The asset could not be saved: ' + (e && e.message ? e.message : e))
    } finally {
      this.setState({ saving: false })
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
        className={`toolbar-button ${this.state.saving ? 'disabled' : ''}`}
        onClick={() => { if (!this.state.saving) this.save(asset) }}
        title={'Save the edits made in the preview to ' + asset.name}
      >
        <i className='fa fa-floppy-o' />{this.state.saving ? 'Saving..' : 'Save edits'}
      </div>
    )
  }
}

Studio.addToolbarComponent(SaveEditsButton)
