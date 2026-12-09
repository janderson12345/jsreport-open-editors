// Report previews: a docx / xlsx preview shows the document in open-docx-editor / open-xlsx-editor instead of
// uploading it to Office Online.
//
// The office recipes (docx, xlsx, html-to-xlsx, ...) call @jsreport/office's response(), which uploads to Office Online
// only for an office preview request (options.office.preview, else options.preview). Before the recipe runs this
// turns that off for the request, so the recipe returns the plain file; after it, the file is replaced with the
// wrapper page that shows it in the editor. pptx previews are left to Office Online.

const { response } = require('@jsreport/office')
const wrapperPage = require('./wrapperPage')
const resolveDocx = require('./docxOptions')
const resolveXlsx = require('./xlsxOptions')
const { maxBytes, parseAddress, editorOrigin } = require('./config')

const resolvers = { docx: resolveDocx, xlsx: resolveXlsx }

const isTrue = (v) => v === true || v === 'true'
const isFalse = (v) => v === false || v === 'false'

function isOfficePreview (req) {
  const office = req.options.office

  if (office != null && office.preview != null) {
    return isTrue(office.preview)
  }

  return isTrue(req.options.preview)
}

module.exports = (reporter, definition) => {
  const options = definition.options || {}
  // main.js refuses to start with an address on Studio's own port, so it is the editor's address when set
  const address = parseAddress(options, reporter.logger)

  reporter.beforeRenderListeners.add('open-editors', (req) => {
    if (req.options == null || !isOfficePreview(req) || isFalse(req.options.openEditors)) {
      return
    }

    if (req.template != null && req.template.recipe === 'pptx') {
      return
    }

    req.context.openEditors = { preview: true }
    req.options.office = { ...req.options.office, preview: false }
  })

  reporter.afterRenderListeners.add('open-editors', async (req, res) => {
    if (req.context.openEditors == null || req.context.openEditors.preview !== true) {
      return
    }

    const kind = res.meta.officeDocumentType

    if (kind !== 'docx' && kind !== 'xlsx') {
      return
    }

    const requestOptions = req.options.openEditors != null && typeof req.options.openEditors === 'object' ? req.options.openEditors[kind] : undefined
    const resolved = resolvers[kind]({ config: options[kind], requestOptions, kind: 'report', logger: reporter.logger, req })
    const buffer = await res.output.getBuffer()

    if (resolved === false) {
      // this type is set to Office Online (extensions.open-editors.<kind>: false): the preview it would have had
      req.options.office = { ...req.options.office, preview: true }
      await response({
        previewOptions: reporter.options.office != null && reporter.options.office.preview != null ? reporter.options.office.preview : {},
        officeDocumentType: kind,
        buffer,
        logger: reporter.logger
      }, req, res)
      return
    }

    const limit = maxBytes(options)

    if (buffer.length > limit) {
      reporter.logger.warn(`${kind} file of ${buffer.length} bytes is too big for the editor preview (over ${limit}). Returning the plain document.`, req)
      return
    }

    const baseUrl = address != null
      ? address.url
      : (req.context.http != null && req.context.http.baseUrl != null ? String(req.context.http.baseUrl).replace(/\/$/, '') : '')

    reporter.logger.debug(`preparing ${kind} preview with open-${kind}-editor`, req)

    const html = wrapperPage({
      kind,
      editorUrl: `${baseUrl}/open-editors/editor/${kind}`,
      editorOrigin: editorOrigin(options, address, baseUrl),
      buffer,
      fileName: `${res.meta.reportName || 'document'}.${kind}`,
      // run results are not edited: only a template's asset is (its preview, with Studio's Save edits)
      settings: { ...resolved.editor, readOnly: true }
    })

    await res.output.update(Buffer.from(html))
    res.meta.contentType = 'text/html'
    res.meta.fileExtension = 'html'
  })
}
