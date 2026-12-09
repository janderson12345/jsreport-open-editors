const editorSettings = {
  anyOf: [
    { type: 'boolean' },
    { type: 'string', enum: ['true', 'false'] },
    { type: 'object' }
  ]
}

module.exports = {
  name: 'open-editors',
  main: './lib/main.js',
  worker: './lib/worker.js',
  optionsSchema: {
    extensions: {
      'open-editors': {
        type: 'object',
        properties: {
          // docx / xlsx: false keeps Office Online for that type; an object sets the editor (ribbon, fonts, features...)
          docx: { ...editorSettings, description: 'open-docx-editor settings for docx previews, or false for Office Online' },
          xlsx: { ...editorSettings, description: 'open-xlsx-editor settings for xlsx previews, or false for Office Online' },
          sandbox: {
            type: ['boolean', 'string'],
            default: true,
            description: 'Run the editor page in a sandbox (an opaque origin). Turn off only for a browser that refuses sandboxed pages.'
          },
          address: {
            type: 'string',
            description: 'Serve the editor page from another address (another domain than Studio), e.g. http://previews.example.net'
          },
          addressPort: {
            type: ['number', 'string'],
            description: 'The port jsreport listens on for the address (default: the port in the address; needed for an https address behind a proxy)'
          },
          addressHost: {
            type: 'string',
            description: 'The interface to listen on for the address (default 127.0.0.1; 0.0.0.0 in a container)'
          },
          maxBytes: {
            type: ['number', 'string'],
            description: 'Bigger documents are returned for download instead of shown in the editor (default 50 MB)'
          }
        }
      }
    }
  },
  requires: {
    core: '4.x.x',
    studio: '4.x.x'
  }
}
