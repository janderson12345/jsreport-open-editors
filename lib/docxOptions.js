// Settings for the open-docx-editor docx preview.
//
// From the server configuration, extensions.open-editors.docx:
//   false                     -> no editor; docx previews go to Office Online as before
//   true / not set            -> the editor with its defaults
//   { ...settings, report: { ...settings, download }, asset: { ...settings, save } }
//                             -> settings for both kinds of preview, and per kind (the kind wins)
// From a report request, options.openEditors.docx: { ...settings, download } for that run only; fonts can't be set there.
//
// settings: readOnly, zoom, ribbon, toolbar, forms, author, features, fonts (the shared configuration only, not
// report/asset or per run: the font routes follow the shared settings).
// Fonts default to { base: 'local', omf: false }: nothing is fetched from jsDelivr unless configured.
// Unknown keys and invalid values are dropped with a warning, so only checked plain values reach the page.

const ZOOM_MODES = ['fitWidth', 'pageWidth', 'onePage']
const RIBBONS = ['simple', 'classic']
const { MAX_ENTRIES, isObject, toBoolean, isText, readFeatures, mergeSettings } = require('./editorShared')

const toZoom = (v) => {
  if (ZOOM_MODES.includes(v)) { return v }
  const n = typeof v === 'string' && v.trim() !== '' ? Number(v) : v
  return typeof n === 'number' && n >= 0.1 && n <= 5 ? n : undefined
}

function readFonts (value, warn) {
  if (!isObject(value)) {
    warn('fonts', value)
    return undefined
  }

  const fonts = {}

  for (const key of Object.keys(value)) {
    const v = value[key]

    if (key === 'omfDownload') {
      // read by jsreport-docx when the server starts; nothing for the page
      continue
    }

    if (key === 'base' || key === 'omf') {
      // 'local': base, the stand-in fonts jsreport serves from the open-docx-editor package;
      // omf, the open-metric-fonts in the folder fonts.omfDownload fills
      if (toBoolean(v) === false) {
        fonts[key] = false
      } else if (isText(v)) {
        fonts[key] = v
      } else {
        warn(`fonts.${key}`, v)
      }
    } else if (key === 'substitutes' && isObject(v) && Object.keys(v).length <= MAX_ENTRIES) {
      const substitutes = {}

      for (const font of Object.keys(v)) {
        const s = v[font]

        if (isText(font) && isText(s)) {
          substitutes[font] = s
        } else if (isText(font) && isObject(s) && isText(s.family) && (s.url == null || isText(s.url))) {
          substitutes[font] = s.url == null ? { family: s.family } : { family: s.family, url: s.url }
        } else {
          warn(`fonts.substitutes.${font}`, s)
        }
      }

      fonts.substitutes = substitutes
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

    switch (key) {
      case 'readOnly':
      case 'toolbar':
      case 'forms':
        if (toBoolean(v) != null) { settings[key] = toBoolean(v) } else { warn(key, v) }
        break
      case 'zoom':
        if (toZoom(v) != null) { settings.zoom = toZoom(v) } else { warn(key, v) }
        break
      case 'ribbon':
        if (RIBBONS.includes(v)) { settings.ribbon = v } else { warn(key, v) }
        break
      case 'author':
        if (isText(v)) { settings.author = v } else { warn(key, v) }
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
        // the per-kind sections, read by resolveDocxEditorOptions
        break
      default:
        if (key === extra && toBoolean(v) != null) { settings[key] = toBoolean(v) } else { warn(key, v) }
    }
  }

  return settings
}

const merge = (...all) => mergeSettings(['features', 'fonts'], ...all)

// false when docx previews don't use the editor, else { editor, download } (report) or { editor, save } (asset)
module.exports = function resolveDocxEditorOptions ({ config, requestOptions, kind, logger, req }) {
  if (toBoolean(config) === false) {
    return false
  }

  const extra = kind === 'asset' ? 'save' : 'download'
  const warner = (source) => (key, value) => {
    if (logger != null) {
      logger.warn(`Ignoring invalid docx editor setting ${source}${key ? '.' + key : ''}: ${JSON.stringify(value)}`, req)
    }
  }

  const fromConfig = isObject(config) ? config : {}
  const settings = merge(
    readSettings(fromConfig, { extra: null, allowFonts: true }, warner('extensions.open-editors.docx')),
    readSettings(fromConfig[kind], { extra, allowFonts: false }, warner(`extensions.open-editors.docx.${kind}`)),
    kind === 'report' ? readSettings(requestOptions, { extra, allowFonts: false }, warner('options.openEditors.docx')) : {}
  )

  // the stand-in fonts jsreport serves itself, and no open-metric-fonts: no font requests leave this server
  // and the one-line (simple) ribbon, so the preview starts with the most room for the document
  const { [extra]: enabled, ...editor } = merge({ zoom: 'fitWidth', ribbon: 'simple', fonts: { base: 'local', omf: false } }, settings)

  // nothing to download or save when the document can't be edited
  return { editor, [extra]: enabled !== false && editor.readOnly !== true }
}
