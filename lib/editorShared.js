// Helpers shared by the open-docx-editor and open-xlsx-editor preview pages and their settings.

const NAME = /^[A-Za-z][A-Za-z0-9-]*$/
const MAX_TEXT = 200
const MAX_ENTRIES = 100

const isObject = (v) => v != null && typeof v === 'object' && !Array.isArray(v)
// settings from environment variables arrive as text
const toBoolean = (v) => v === true || v === 'true' ? true : v === false || v === 'false' ? false : undefined
const isText = (v) => typeof v === 'string' && v.length > 0 && v.length <= MAX_TEXT

// { name: boolean } with at most MAX_ENTRIES plain names, or undefined
function readFeatures (v) {
  if (isObject(v) && Object.keys(v).length <= MAX_ENTRIES && Object.keys(v).every((k) => NAME.test(k) && toBoolean(v[k]) != null)) {
    return Object.fromEntries(Object.keys(v).map((k) => [k, toBoolean(v[k])]))
  }

  return undefined
}

// later settings win; the object-valued keys are merged one level deep
function mergeSettings (objectKeys, ...all) {
  const result = {}

  for (const settings of all) {
    for (const key of Object.keys(settings)) {
      if (objectKeys.includes(key)) {
        result[key] = { ...result[key], ...settings[key] }
      } else {
        result[key] = settings[key]
      }
    }
  }

  return result
}

function escapeHtml (str) {
  return String(str).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]))
}

// a JSON value that is safe to put inside an inline <script>
const SCRIPT_UNSAFE = new RegExp('[<' + String.fromCharCode(0x2028, 0x2029) + ']', 'g')

function scriptJson (value) {
  return JSON.stringify(value).replace(SCRIPT_UNSAFE, (c) => '\\u' + c.charCodeAt(0).toString(16).padStart(4, '0'))
}

module.exports = { NAME, MAX_TEXT, MAX_ENTRIES, isObject, toBoolean, isText, readFeatures, mergeSettings, escapeHtml, scriptJson }
