const should = require('should')
const resolveXlsxEditorOptions = require('../lib/xlsxOptions')

describe('xlsx editor options', () => {
  let warnings

  const logger = {
    debug: () => {},
    warn: (m) => warnings.push(m),
    error: () => {}
  }

  beforeEach(() => {
    warnings = []
  })

  it('should default to an editable editor with download and save', () => {
    should(resolveXlsxEditorOptions({ config: undefined, kind: 'report', logger })).be.eql({ editor: { ribbon: 'simple', fonts: { base: 'local' } }, download: true })
    should(resolveXlsxEditorOptions({ config: true, kind: 'asset', logger })).be.eql({ editor: { ribbon: 'simple', fonts: { base: 'local' } }, save: true })
  })

  it('should return false when the editor is turned off', () => {
    should(resolveXlsxEditorOptions({ config: false, kind: 'report', logger })).be.false()
    should(resolveXlsxEditorOptions({ config: 'false', kind: 'asset', logger })).be.false()
  })

  it('should let the kind section win over the shared settings', () => {
    const config = { ribbon: 'simple', theme: 'dark', features: { insert: false }, report: { readOnly: true, features: { 'page-layout': false } }, asset: { save: false } }

    should(resolveXlsxEditorOptions({ config, kind: 'report', logger })).be.eql({
      editor: { ribbon: 'simple', fonts: { base: 'local' }, theme: 'dark', readOnly: true, features: { insert: false, 'page-layout': false } },
      download: false
    })
    should(resolveXlsxEditorOptions({ config, kind: 'asset', logger })).be.eql({
      editor: { ribbon: 'simple', fonts: { base: 'local' }, theme: 'dark', features: { insert: false } },
      save: false
    })
    should(warnings).be.eql([])
  })

  it('should apply request settings to report previews only', () => {
    const config = { report: { readOnly: true } }
    const requestOptions = { readOnly: false, locale: 'de-DE', download: false }

    should(resolveXlsxEditorOptions({ config, requestOptions, kind: 'report', logger })).be.eql({ editor: { ribbon: 'simple', fonts: { base: 'local' }, readOnly: false, locale: 'de-DE' }, download: false })
    should(resolveXlsxEditorOptions({ config, requestOptions, kind: 'asset', logger })).be.eql({ editor: { ribbon: 'simple', fonts: { base: 'local' } }, save: true })
  })

  it('should drop invalid and unknown settings with a warning', () => {
    const requestOptions = {
      ribbon: 'fancy',
      theme: 'neon',
      readOnly: 'yes',
      locale: 'de-DE"><script>',
      author: 'x'.repeat(201),
      features: { 'bad key': true },
      fonts: { omf: 'https://example.com/fonts/' },
      onSave: 'alert(1)',
      save: true
    }

    should(resolveXlsxEditorOptions({ config: {}, requestOptions, kind: 'report', logger })).be.eql({ editor: { ribbon: 'simple', fonts: { base: 'local' } }, download: true })
    should(warnings.length).be.eql(9)
  })

  it('should read settings given as text, as environment variables give them', () => {
    const config = { readOnly: 'true', statusBar: 'false', features: { insert: 'false' }, fonts: { omf: 'false' }, asset: { save: 'false' } }

    should(resolveXlsxEditorOptions({ config, kind: 'asset', logger })).be.eql({
      editor: { ribbon: 'simple', readOnly: true, statusBar: false, features: { insert: false }, fonts: { base: 'local' } },
      save: false
    })
    should(warnings.length).be.eql(0)
  })

  it('should take the open-metric-fonts URL from the configuration only', () => {
    should(resolveXlsxEditorOptions({ config: { fonts: { omf: '/fonts/omf/1.2.0/', base: 'local' } }, kind: 'report', logger }).editor.fonts).be.eql({
      base: 'local',
      omf: '/fonts/omf/1.2.0/'
    })
    should(warnings.length).be.eql(0)
  })

  it('should read fonts.base: local by default, false to leave the stand-ins out, nothing else', () => {
    const warnings = []
    const log = { warn: (m) => warnings.push(m) }
    should(resolveXlsxEditorOptions({ config: { fonts: { base: false } }, kind: 'asset', logger: log }).editor.fonts).be.eql({ base: false })
    should(resolveXlsxEditorOptions({ config: { fonts: { base: 'https://example.com/x/' } }, kind: 'asset', logger: log }).editor.fonts).be.eql({ base: 'local' })
    warnings.length.should.be.eql(1)
  })
})
