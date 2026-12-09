const path = require('path')
const fs = require('fs')
const should = require('should')
const supertest = require('supertest')
const JsReport = require('@jsreport/jsreport-core')

const fixture = (name) => fs.readFileSync(path.join(__dirname, 'fixtures', name))

function createReporter (editors = {}) {
  return JsReport({ httpPort: 5496, store: { provider: 'memory' }, templatingEngines: { strategy: 'in-process' } })
    .use(require('@jsreport/jsreport-express')())
    .use(require('@jsreport/jsreport-handlebars')())
    .use(require('@jsreport/jsreport-assets')())
    .use(require('@jsreport/jsreport-docx')())
    .use(require('@jsreport/jsreport-xlsx')())
    .use(require('../')(editors))
}

async function docxTemplate (reporter) {
  await reporter.documentStore.collection('assets').insert({ name: 'letter.docx', shortid: 'letter', content: fixture('letter.docx') })
  return { recipe: 'docx', engine: 'handlebars', docx: { templateAssetShortid: 'letter' } }
}

describe('open-editors report previews', () => {
  let reporter

  afterEach(() => reporter && reporter.close())

  it('returns the wrapper page for a docx preview', async () => {
    reporter = createReporter()
    await reporter.init()

    const res = await reporter.render({ template: await docxTemplate(reporter), options: { preview: true } })
    const html = (await res.output.getBuffer()).toString()

    res.meta.contentType.should.be.eql('text/html')
    html.should.containEql('<meta name="jsreport-open-editors" content="docx">')
    html.should.containEql('/open-editors/editor/docx')
    html.should.containEql('"readOnly":true')
    html.should.not.containEql('view.officeapps.live.com')
  })

  it('returns the plain document without preview', async () => {
    reporter = createReporter()
    await reporter.init()

    const res = await reporter.render({ template: await docxTemplate(reporter) })
    const buf = await res.output.getBuffer()

    buf.slice(0, 2).toString().should.be.eql('PK')
  })

  it('keeps Office Online when the type is set to false', async () => {
    reporter = createReporter({ docx: false })
    await reporter.init()

    const res = await reporter.render({ template: await docxTemplate(reporter), options: { preview: true, office: { preview: true } } })
    const html = (await res.output.getBuffer()).toString()

    html.should.not.containEql('jsreport-open-editors')
  })

  it('returns the plain document when it is over maxBytes', async () => {
    reporter = createReporter({ maxBytes: 10 })
    await reporter.init()

    const res = await reporter.render({ template: await docxTemplate(reporter), options: { preview: true } })
    const buf = await res.output.getBuffer()

    buf.slice(0, 2).toString().should.be.eql('PK')
  })

  it('options.openEditors false gives the upstream preview', async () => {
    reporter = createReporter()
    await reporter.init()

    const res = await reporter.render({ template: await docxTemplate(reporter), options: { preview: true, openEditors: false } })
    const html = (await res.output.getBuffer()).toString()

    html.should.not.containEql('jsreport-open-editors')
  })
})

describe('open-editors routes', () => {
  let reporter

  afterEach(() => reporter && reporter.close())

  it('serves the editor page sandboxed', async () => {
    reporter = createReporter()
    await reporter.init()

    const res = await supertest(reporter.express.app).get('/open-editors/editor/docx').expect(200)

    res.headers['content-security-policy'].should.be.eql('sandbox allow-scripts allow-downloads allow-modals')
    res.text.should.containEql('mountDocxEditor')
  })

  it('serves no editor page for other kinds', async () => {
    reporter = createReporter()
    await reporter.init()

    await supertest(reporter.express.app).get('/open-editors/editor/pptx').expect(404)
  })

  it('serves the editor bundles with CORS', async () => {
    reporter = createReporter()
    await reporter.init()

    const res = await supertest(reporter.express.app).get('/xlsx-editor/open-xlsx-editor.js').expect(200)
    res.headers['access-control-allow-origin'].should.be.eql('*')
    await supertest(reporter.express.app).get('/docx-editor/package.json').expect(404)
  })

  it('shows a docx asset in the editor', async () => {
    reporter = createReporter()
    await reporter.init()
    const asset = await reporter.documentStore.collection('assets').insert({ name: 'letter.docx', content: fixture('letter.docx') })

    const res = await supertest(reporter.express.app).get(`/assets/office/${asset._id}/content`).expect(200)

    res.text.should.containEql('<meta name="jsreport-open-editors" content="docx">')
    res.text.should.containEql(`"assetId":"${asset._id}"`)
    res.text.should.containEql('"save":true')
    res.text.should.not.containEql('"readOnly":true')
  })

  it('leaves a pptx asset to jsreport-assets', async () => {
    reporter = createReporter()
    await reporter.init()
    const asset = await reporter.documentStore.collection('assets').insert({ name: 'deck.pptx', content: Buffer.from('not really a deck') })

    const res = await supertest(reporter.express.app).get(`/assets/office/${asset._id}/content`)

    should(res.text || '').not.containEql('jsreport-open-editors')
  })

  it('leaves a missing asset to jsreport-assets', async () => {
    reporter = createReporter()
    await reporter.init()

    const res = await supertest(reporter.express.app).get('/assets/office/missing/content')
    res.status.should.not.be.eql(200)
  })
})

describe('open-editors address', () => {
  let reporter

  afterEach(() => reporter && reporter.close())

  it('refuses an address on Studio\'s port', async () => {
    reporter = createReporter({ address: 'http://localhost:5496' })
    await reporter.init().should.be.rejectedWith(/Studio's own/)
    reporter = null
  })

  it('serves the editor page only on the address', async () => {
    reporter = createReporter({ address: 'http://localhost:5497' })
    await reporter.init()

    await supertest(reporter.express.app).get('/open-editors/editor/docx').expect(404)
    const res = await supertest('http://localhost:5497').get('/open-editors/editor/docx').expect(200)
    res.headers['content-security-policy'].should.containEql('allow-same-origin')
    await supertest('http://localhost:5497').get('/api/ping').expect(404)
  })

  it('refuses requests from the address on Studio\'s address', async () => {
    reporter = createReporter({ address: 'http://localhost:5497' })
    await reporter.init()

    await supertest(reporter.express.app).post('/api/report').set('Origin', 'http://localhost:5497').send({}).expect(403)
    await supertest(reporter.express.app).get('/api/ping')
      .set('Cookie', 'session=x').set('Sec-Fetch-Site', 'cross-site').set('Sec-Fetch-Mode', 'no-cors').set('Sec-Fetch-Dest', 'image')
      .expect(403)
    await supertest(reporter.express.app).get('/api/ping').expect(200)
  })

  it('points report previews at the address', async () => {
    reporter = createReporter({ address: 'http://localhost:5497' })
    await reporter.init()

    const res = await reporter.render({ template: await docxTemplate(reporter), options: { preview: true } })
    const html = (await res.output.getBuffer()).toString()

    html.should.containEql('"editorUrl":"http://localhost:5497/open-editors/editor/docx"')
    html.should.containEql('"editorOrigin":"http://localhost:5497"')
  })
})

describe('open-editors security', () => {
  let reporter

  afterEach(() => reporter && reporter.close())

  it('needs the login for an asset preview when authentication is on', async () => {
    reporter = JsReport({ httpPort: 5496, store: { provider: 'memory' } })
      .use(require('@jsreport/jsreport-express')())
      .use(require('@jsreport/jsreport-authentication')({ cookieSession: { secret: 'test secret' }, admin: { username: 'admin', password: 'password' } }))
      .use(require('@jsreport/jsreport-assets')())
      .use(require('../')())
    await reporter.init()
    const asset = await reporter.documentStore.collection('assets').insert({ name: 'letter.docx', content: fixture('letter.docx') })

    const anonymous = await supertest(reporter.express.app).get(`/assets/office/${asset._id}/content`)
    anonymous.status.should.be.eql(401)
    should(anonymous.text || '').not.containEql('jsreport-open-editors')

    const admin = await supertest(reporter.express.app).get(`/assets/office/${asset._id}/content`)
      .set('Authorization', 'Basic ' + Buffer.from('admin:password').toString('base64'))
      .expect(200)
    admin.text.should.containEql('<meta name="jsreport-open-editors" content="docx">')
  })

  it('gives the wrapper a content policy and the sandboxed editor origin', async () => {
    reporter = createReporter()
    await reporter.init()
    const asset = await reporter.documentStore.collection('assets').insert({ name: 'letter.docx', content: fixture('letter.docx') })

    const res = await supertest(reporter.express.app).get(`/assets/office/${asset._id}/content`).expect(200)
    const nonce = /<script nonce="([^"]+)">/.exec(res.text)[1]

    res.text.should.containEql(`script-src &#39;nonce-${nonce}&#39;`)
    res.text.should.containEql('default-src &#39;none&#39;')
    res.text.should.containEql('"editorOrigin":"null"')
  })

  it('escapes a file name and settings that try to end the script', () => {
    const html = require('../lib/wrapperPage')({
      kind: 'docx',
      editorUrl: 'http://localhost/open-editors/editor/docx',
      editorOrigin: 'null',
      buffer: Buffer.from('x'),
      fileName: '</script><script>alert(1)</script>.docx',
      settings: { title: '</script><img src=x>' }
    })

    html.should.not.containEql('<script>alert(1)')
    html.should.not.containEql('<img src=x>')
    html.should.containEql('&lt;/script&gt;')
  })
})

describe('open-editors fonts', () => {
  let reporter
  let root

  beforeEach(() => {
    root = fs.mkdtempSync(path.join(require('os').tmpdir(), 'open-editors-fonts-'))
    const dir = path.join(root, 'docx-editor-fonts', '1.2.0', 'lagoon', 'files')
    fs.mkdirSync(dir, { recursive: true })
    fs.writeFileSync(path.join(dir, 'lagoon-latin-400-normal.woff2'), 'not really a font')
  })

  afterEach(async () => {
    if (reporter) await reporter.close()
    fs.rmSync(root, { recursive: true, force: true })
  })

  function withRoot (editors) {
    return JsReport({ httpPort: 5496, rootDirectory: root, store: { provider: 'memory' } })
      .use(require('@jsreport/jsreport-express')())
      .use(require('@jsreport/jsreport-assets')())
      .use(require('../')(editors))
  }

  it('serves the shared open-metric-fonts when only xlsx asks for them', async () => {
    reporter = withRoot({ xlsx: { fonts: { omf: 'local' } } })
    await reporter.init()

    const res = await supertest(reporter.express.app).get('/docx-editor/fonts/omf/lagoon/files/lagoon-latin-400-normal.woff2').expect(200)
    res.headers['content-type'].should.be.eql('font/woff2')
    res.headers['access-control-allow-origin'].should.be.eql('*')
    await supertest(reporter.express.app).get('/docx-editor/fonts/omf/lagoon/files/..%2f..%2fx.woff2').expect(404)
  })

  it('serves no open-metric-fonts unless a type asks for them', async () => {
    reporter = withRoot({})
    await reporter.init()

    await supertest(reporter.express.app).get('/docx-editor/fonts/omf/lagoon/files/lagoon-latin-400-normal.woff2').expect(404)
  })

  it('passes xlsx fonts.omf local to the page and keeps omfDownload off it', async () => {
    reporter = withRoot({ xlsx: { fonts: { omf: 'local', omfDownload: { families: ['Tahoma'] } } } })
    await reporter.init()
    const asset = await reporter.documentStore.collection('assets').insert({ name: 'book.xlsx', content: Buffer.from('PK') })

    const res = await supertest(reporter.express.app).get(`/assets/office/${asset._id}/content`).expect(200)
    res.text.should.containEql('"fonts":{"base":"local","omf":"local"}')
    res.text.should.not.containEql('omfDownload')
  })

  it('maps fonts.omf local to the served folder for both editors', async () => {
    reporter = withRoot({})
    await reporter.init()

    for (const kind of ['docx', 'xlsx']) {
      const res = await supertest(reporter.express.app).get(`/open-editors/editor/${kind}`).expect(200)
      res.text.should.containEql('"omf":"/docx-editor/fonts/omf/"')
      res.text.should.containEql("if (settings.fonts.omf === 'local') settings.fonts.omf = base + info.omf")
    }
  })
})

describe('open-editors own Save', () => {
  const page = (opts) => require('../lib/wrapperPage')({
    kind: 'docx',
    editorUrl: 'http://localhost/open-editors/editor/docx',
    editorOrigin: 'null',
    buffer: Buffer.from('x'),
    fileName: 'a.docx',
    settings: {},
    ...opts
  })

  it('lets the editor save only in an asset preview that may save', () => {
    page({ assetId: 'a1', save: true }).should.containEql('"assetId":"a1","save":true')
    page({}).should.containEql('"assetId":null,"save":false')
    page({ assetId: 'a1', save: false }).should.containEql('"save":false')
  })

  it('passes the editor\'s file to Studio on its own origin only, and Studio\'s answer back to the editor', () => {
    const html = page({ assetId: 'a1', save: true })
    html.should.containEql("window.parent.postMessage({ type: 'open-editors-save-file', assetId: config.assetId, id: msg.id, bytes: msg.bytes }, location.origin)")
    html.should.containEql('event.source === window.parent && event.source !== window && event.origin === location.origin')
    html.should.containEql("error: 'Saving is turned off here'")
    html.should.containEql('save: config.save && config.assetId != null')
  })

  it('gives the editors an onSaveFile only when saving is allowed, and no Ctrl+S handler of its own', () => {
    for (const kind of ['docx', 'xlsx']) {
      const html = require('../lib/editorPage')(kind)
      html.should.containEql('settings.onSaveFile = (bytes) => saveFile(bytes)')
      html.should.containEql('if (canSave) {')
      html.should.containEql('editor.requestSave().then(')
      html.should.containEql('await Promise.race([opened, ')
      html.should.containEql("throw new Error('the file did not finish opening, so nothing was saved')")
      html.should.containEql('markOpened(true)')
      html.should.not.containEql('keydown')
      html.should.not.containEql('settings.onSave =')
    }
  })

  it('loads the served stand-in fonts in the xlsx editor and keeps base off the xlsx editor settings', () => {
    const html = require('../lib/editorPage')('xlsx')
    html.should.containEql('"standIns":"/docx-editor/fonts/fonts.css"')
    html.should.containEql("if (kind === 'xlsx' && settings.fonts != null) delete settings.fonts.base")
  })
})
