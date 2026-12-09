const should = require('should')
const resolveDocxEditorOptions = require('../lib/docxOptions')

// fonts by default: the stand-ins jsreport serves, no open-metric-fonts (nothing from jsDelivr)
const FONTS = { base: 'local', omf: false }

describe('docx editor options', () => {
  let warnings

  const logger = {
    debug: () => {},
    warn: (m) => warnings.push(m),
    error: () => {}
  }

  beforeEach(() => {
    warnings = []
  })

  it('should default to an editable fitWidth editor with download and save', () => {
    should(resolveDocxEditorOptions({ config: undefined, kind: 'report', logger })).be.eql({ editor: { zoom: 'fitWidth', ribbon: 'simple', fonts: FONTS }, download: true })
    should(resolveDocxEditorOptions({ config: true, kind: 'asset', logger })).be.eql({ editor: { zoom: 'fitWidth', ribbon: 'simple', fonts: FONTS }, save: true })
  })

  it('should return false when the editor is turned off', () => {
    should(resolveDocxEditorOptions({ config: false, kind: 'report', logger })).be.false()
  })

  it('should let the kind section win over the shared settings', () => {
    const config = { zoom: 'pageWidth', ribbon: 'simple', features: { comments: false }, report: { readOnly: true, features: { trackChanges: false } }, asset: { save: false } }

    should(resolveDocxEditorOptions({ config, kind: 'report', logger })).be.eql({
      editor: { zoom: 'pageWidth', fonts: FONTS, ribbon: 'simple', readOnly: true, features: { comments: false, trackChanges: false } },
      download: false
    })
    should(resolveDocxEditorOptions({ config, kind: 'asset', logger })).be.eql({
      editor: { zoom: 'pageWidth', fonts: FONTS, ribbon: 'simple', features: { comments: false } },
      save: false
    })
  })

  it('should apply request settings to report previews only', () => {
    const config = { report: { readOnly: true } }
    const requestOptions = { readOnly: false, zoom: 1.5, download: false }

    should(resolveDocxEditorOptions({ config, requestOptions, kind: 'report', logger })).be.eql({ editor: { zoom: 1.5, ribbon: 'simple', fonts: FONTS, readOnly: false }, download: false })
    should(resolveDocxEditorOptions({ config, requestOptions, kind: 'asset', logger })).be.eql({ editor: { zoom: 'fitWidth', ribbon: 'simple', fonts: FONTS }, save: true })
  })

  it('should drop invalid and unknown settings with a warning', () => {
    const requestOptions = {
      zoom: 9,
      ribbon: 'fancy',
      readOnly: 'yes',
      author: 'x'.repeat(201),
      features: { 'bad key': true },
      fonts: { base: 'https://example.com/fonts/' },
      onSave: 'alert(1)',
      save: true
    }

    should(resolveDocxEditorOptions({ config: {}, requestOptions, kind: 'report', logger })).be.eql({ editor: { zoom: 'fitWidth', ribbon: 'simple', fonts: FONTS }, download: true })
    should(warnings.length).be.eql(8)
  })

  it('should read settings given as text, as environment variables give them', () => {
    const config = { readOnly: 'true', zoom: '1.25', features: { comments: 'false' }, fonts: { omf: 'false' }, asset: { save: 'false' } }

    should(resolveDocxEditorOptions({ config, kind: 'asset', logger })).be.eql({
      editor: { zoom: 1.25, ribbon: 'simple', fonts: FONTS, readOnly: true, features: { comments: false } },
      save: false
    })
    should(resolveDocxEditorOptions({ config: 'false', kind: 'report', logger })).be.false()
    should(warnings.length).be.eql(0)
  })

  it('should take fonts from the configuration', () => {
    const config = { fonts: { base: 'local', omf: false, substitutes: { Grandview: 'Inter', Seaford: { family: 'Lato', url: '/fonts/lato.woff2' }, Bad: 3 } } }

    should(resolveDocxEditorOptions({ config, kind: 'report', logger }).editor.fonts).be.eql({
      base: 'local',
      omf: false,
      substitutes: { Grandview: 'Inter', Seaford: { family: 'Lato', url: '/fonts/lato.woff2' } }
    })
    should(warnings.length).be.eql(1)
  })

  it('should keep a configured font URL and refuse fonts in the report/asset sections', () => {
    const config = { fonts: { omf: 'https://fonts.example.com/omf/' }, asset: { fonts: { omf: 'local' } } }

    should(resolveDocxEditorOptions({ config, kind: 'asset', logger }).editor.fonts).be.eql({ base: 'local', omf: 'https://fonts.example.com/omf/' })
    should(warnings.length).be.eql(1)
  })
})
