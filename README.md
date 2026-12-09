# jsreport-open-editors

A jsreport 4 extension that shows docx and xlsx previews in the browser with
[open-docx-editor](https://www.npmjs.com/package/open-docx-editor) and
[open-xlsx-editor](https://www.npmjs.com/package/open-xlsx-editor). It replaces the Office Online previews, so the
documents are never uploaded to an outside server.

- **Report previews.** Studio's preview of a docx or xlsx report (the Run result) opens it in the editor, read-only:
  a run result is output, not something to edit. Studio's own download still works. This covers the docx, xlsx and html-to-xlsx recipes, and any recipe that uses `@jsreport/office`. pptx stays on
  Office Online.
- **Asset previews.** The preview of a `.docx` / `.xlsx` asset opens in the editor, and so does the asset shown on a
  docx template's tab. The **Save edits** toolbar button writes the edited file back to the asset.

No change to jsreport is needed.

## Install

```sh
npm install jsreport-open-editors
```

To drop the Office Online notice Studio shows before a preview, also set `office.preview.showWarning: false`.

## Configuration

```json
{
  "office": { "preview": { "showWarning": false } },
  "extensions": {
    "open-editors": {
      "docx": { "ribbon": "simple", "fonts": { "base": "local" } },
      "xlsx": {},
      "address": "http://previews.example.net",
      "addressPort": 5489
    }
  }
}
```

| Setting | |
| --- | --- |
| `docx`, `xlsx` | Editor settings for that type, or `false` to keep Office Online for it. A `report` or `asset` section inside applies to one kind only. Report previews are always read-only; `asset: { save: false }` hides the Save edits button. |
| `sandbox` | Default `true`: the editor page runs sandboxed (an opaque origin). Turn it off only for a browser that refuses sandboxed pages. |
| `address`, `addressPort`, `addressHost` | Serve the editor page from its own address instead. Use another domain than Studio's, because a sibling subdomain is the same site. jsreport listens on `addressPort` (default: the address's port) on `addressHost` (default `127.0.0.1`). An https address needs a proxy in front. |
| `maxBytes` | Bigger documents are returned for download instead (default 50 MB). |

A render request can pass `options.openEditors: false` to get the usual preview, or
`options.openEditors: { docx: {...} }` to change the editor settings for that report.

## How it works

The preview response is a small wrapper page that holds the document as data. It frames the editor page, which jsreport
serves at `/open-editors/editor/docx|xlsx`, and hands it the file with `postMessage`. The editor page parses the
document. It is served sandboxed, or on the separate address, so a document that broke the editor could not act with
the Studio session. Studio's Save button asks the wrapper for the edited bytes.

## License

MIT
