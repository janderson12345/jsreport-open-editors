// Settings for the open-xlsx-editor xlsx preview.
//
// From the server configuration, extensions.open-editors.xlsx:
//   false                     -> no editor; xlsx previews go to Office Online as before
//   true / not set            -> the editor with its defaults
//   { ...settings, report: { ...settings, download }, asset: { ...settings, save } }
//                             -> settings for both kinds of preview, and per kind (the kind wins)
// From a report request, options.openEditors.xlsx: { ...settings, download } for that run only; fonts can't be set there.
//
// settings: readOnly, toolbar, ribbon, statusBar, theme, author, locale, calculateOnOpen, errorChecking, features,
// fonts: { base, omf, omfDownload } (configuration only): base 'local' (the default) loads the stand-in fonts jsreport
// serves from open-docx-editor (Carlito for Calibri, Caladea, Liberation), which the xlsx editor picks by name; false
// leaves them out. omf is 'local' (the open-metric-fonts jsreport downloads and serves, shared with docx; see
// omfDownload) or the URL of a folder serving the open-metric-fonts web bundle.
// Unknown keys and invalid values are dropped with a warning, so only checked plain values reach the page.

const { toBoolean, isObject, isText, readFeatures, mergeSettings } = require('./editorShared')

const RIBBONS = ['simple', 'classic']
const THEMES = ['light', 'dark']
const BOOLEANS = ['readOnly', 'toolbar', 'statusBar', 'calculateOnOpen', 'errorChecking']
const LOCALE = /^[A-Za-z]{2,3}(-[A-Za-z0-9]{1,8}){0,3}$/

function readFonts (value, warn) {
  if (!isObject(value)) {
    warn('fonts', value)
    return undefined
  }

  const fonts = {}

  for (const key of Object.keys(value)) {
    const v = value[key]

    if (key === 'omfDownload') {
      // read by main.js when the server starts; nothing for the page
    } else if (key === 'base' && (v === 'local' || toBoolean(v) === false)) {
      fonts.base = v === 'local' ? 'local' : false
    } else if (key === 'omf' && toBoolean(v) === false) {
      // nothing to pass: the editor then uses the stand-ins
    } else if (key === 'omf' && isText(v)) {
      fonts.omf = v
    } else {
      warn(`fonts.${key}`, v)
    }
  }

  return fonts
}

// the checked settings in value; extra: the kind's own switch ('download' or 'save'), allowFonts: configuration only
function readSettings (value, { extra, allowFonts }, warn) {
  const settings = {}

  if (value == null) {
    return settings
  }

  if (!isObject(value)) {
    warn('', value)
    return settings
  }

  for (const key of Object.keys(value)) {
    const v = value[key]

    if (BOOLEANS.includes(key) || key === extra) {
      if (toBoolean(v) != null) { settings[key] = toBoolean(v) } else { warn(key, v) }
      continue
    }

    switch (key) {
      case 'ribbon':
        if (RIBBONS.includes(v)) { settings.ribbon = v } else { warn(key, v) }
        break
      case 'theme':
        if (THEMES.includes(v)) { settings.theme = v } else { warn(key, v) }
        break
      case 'author':
        if (isText(v)) { settings.author = v } else { warn(key, v) }
        break
      case 'locale':
        if (typeof v === 'string' && LOCALE.test(v)) { settings.locale = v } else { warn(key, v) }
        break
      case 'features':
        if (readFeatures(v) != null) { settings.features = readFeatures(v) } else { warn(key, v) }
        break
      case 'fonts':
        if (allowFonts) {
          const fonts = readFonts(v, warn)
          if (fonts != null) { settings.fonts = fonts }
        } else {
          warn(key, v)
        }
        break
      case 'report':
      case 'asset':
        // the per-kind sections, read by resolveXlsxEditorOptions
        break
      default:
        warn(key, v)
    }
  }

  return settings
}

const merge = (...all) => mergeSettings(['features', 'fonts'], ...all)

// false when xlsx previews don't use the editor, else { editor, download } (report) or { editor, save } (asset)
module.exports = function resolveXlsxEditorOptions ({ config, requestOptions, kind, logger, req }) {
  if (toBoolean(config) === false) {
    return false
  }

  const extra = kind === 'asset' ? 'save' : 'download'
  const warner = (source) => (key, value) => {
    if (logger != null) {
      logger.warn(`Ignoring invalid xlsx editor setting ${source}${key ? '.' + key : ''}: ${JSON.stringify(value)}`, req)
    }
  }

  const fromConfig = isObject(config) ? config : {}
  // the one-line (simple) ribbon by default, so the preview starts with the most room for the sheet; the served
  // stand-in fonts by default, as for docx
  const { [extra]: enabled, ...editor } = merge(
    { ribbon: 'simple', fonts: { base: 'local' } },
    readSettings(fromConfig, { extra: null, allowFonts: true }, warner('extensions.open-editors.xlsx')),
    readSettings(fromConfig[kind], { extra, allowFonts: false }, warner(`extensions.open-editors.xlsx.${kind}`)),
    kind === 'report' ? readSettings(requestOptions, { extra, allowFonts: false }, warner('options.openEditors.xlsx')) : {}
  )

  // nothing to download or save when the workbook can't be edited
  return { editor, [extra]: enabled !== false && editor.readOnly !== true }
}
