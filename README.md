# jsreport-open-editors

A jsreport 4 extension that shows docx and xlsx previews in the browser with
[open-docx-editor](https://www.npmjs.com/package/open-docx-editor) and
[open-xlsx-editor](https://www.npmjs.com/package/open-xlsx-editor). It replaces the Office Online previews, so the
documents are never uploaded to an outside server.

- **Report previews.** Studio's preview of a docx or xlsx report (the Run result) opens it in the editor, read-only:
  a run result is output, not something to edit. Studio's own download still works. This covers the docx, xlsx and html-to-xlsx recipes, and any recipe that uses `@jsreport/office`. pptx stays on
  Office Online.
- **Asset previews.** The preview of a `.docx` / `.xlsx` asset opens in the editor, and so does the asset shown on a
  docx template's tab. The editor's own **Save** (File > Save, its Save button, Ctrl+S), or Studio's **Save edits**
  toolbar button, writes the edited file back to the asset.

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
| `docx`, `xlsx` | Editor settings for that type, or `false` to keep Office Online for it. A `report` or `asset` section inside applies to one kind only. Report previews are always read-only; `asset: { save: false }` turns saving off (no Save in the editor). Fonts: see [Fonts](#fonts). |
| `sandbox` | Default `true`: the editor page runs sandboxed (an opaque origin). Turn it off only for a browser that refuses sandboxed pages. |
| `address`, `addressPort`, `addressHost` | Serve the editor page from its own address instead. Use another domain than Studio's, because a sibling subdomain is the same site. jsreport listens on `addressPort` (default: the address's port) on `addressHost` (default `127.0.0.1`). An https address needs a proxy in front. |
| `maxBytes` | Bigger documents are returned for download instead (default 50 MB). |

A render request can pass `options.openEditors: false` to get the usual preview, or
`options.openEditors: { docx: {...} }` to change the editor settings for that report.

## Fonts

A document names its fonts ("Calibri", "Aptos") but rarely contains them. The editors draw the text in the browser and
use, in this order:

1. **Fonts installed on the viewer's computer.** On a PC with Office, Calibri, Cambria and Arial are used as they are.
2. **Stand-in fonts served by jsreport** (both editors; on by default, `fonts: { base: 'local' }`, `false` to turn
   off). These are metric-compatible free fonts from open-docx-editor (about 1.8 MB, a file loaded only when a
   document uses it): Carlito for Calibri, Caladea for Cambria, Liberation for Arial, Times New Roman and Courier New.
   Lines, pages and cell text fit as in Office on a computer without it. The docx editor also has a stand-in for Aptos;
   for Aptos in workbooks, use open-metric-fonts (step 3).
3. **open-metric-fonts** (off by default). These are look-alikes for about 150 more Microsoft fonts (Segoe UI, Tahoma,
   Century Gothic...). With `fonts.omf: 'local'`, jsreport serves them from one folder for both editors. To fill it
   once from the open-metric-fonts GitHub release, set `omfDownload`. Each file is checked against a SHA-256 pinned
   in this extension before it's kept:

   ```json
   "open-editors": {
     "docx": { "fonts": { "omf": "local", "omfDownload": { "families": ["Segoe UI", "Tahoma"] } } },
     "xlsx": { "fonts": { "omf": "local" } }
   }
   ```

   `families` takes `"all"`. The folder is `docx-editor-fonts/` under jsreport's root, or `omfDownload.directory`.
   `omf` can also be the address of a folder you host yourself. No internet access on the server? See
   [Fonts without internet access](#fonts-without-internet-access).
4. **The browser's own fallback.** The text still shows, but lines may break elsewhere than in Word.

Nothing is fetched from outside your server unless you set `omf` to an outside address or turn on `omfDownload`
(github.com, once). A download that fails is logged, jsreport keeps running, and those fonts fall back. Fonts embedded in
a .docx are used first. A font with no stand-in, such as a corporate typeface, falls back to a similar one. Install it on
the viewers' computers or embed it in the template in Word.

### Fonts without internet access

The stand-in fonts (step 2) need nothing at runtime: they ship inside open-docx-editor. Only the open-metric-fonts
(step 3) are downloaded. Without internet access at runtime, use one of these:

- **Through a proxy.** The download honours `HTTPS_PROXY` / `HTTP_PROXY` (and `NO_PROXY`). It reaches `github.com`,
  which redirects release files to GitHub's file hosts (`*.githubusercontent.com`). Allow both.
- **Fill the folder on a connected machine, then copy it.** Run jsreport with the same version of this extension and
  the same `omfDownload` once on a machine with internet access. When the log says the families are downloaded, copy
  the whole `docx-editor-fonts/` folder to the same place on the offline server. There, jsreport finds every family
  present and downloads nothing. Keep `omf: "local"`; `omfDownload` may stay too.
- **By hand.** From the open-metric-fonts release that this extension's editors use (now
  [v1.2.0](https://github.com/open-metric-fonts/open-metric-fonts/releases/tag/v1.2.0)), get `SHA256SUMS.txt` and the
  `<package>-1.2.0.zip` files you want. Check each zip against `SHA256SUMS.txt`, for example with
  `Get-FileHash <zip> -Algorithm SHA256` in PowerShell or `sha256sum -c SHA256SUMS.txt --ignore-missing`. Then lay out
  each package from its zip's `<package>/web/` folder like this:

  ```text
  docx-editor-fonts/          (or your omfDownload.directory; relative to jsreport's root)
    1.2.0/
      <package>/
        LICENSE               from <package>/web/LICENSE
        files/*.woff2         from <package>/web/files/*.woff2
  ```

  A package is served once its `files/` folder exists. Set `omf: "local"` and leave `omfDownload` out.

After an update of this extension, check its README for the open-metric-fonts release it uses. A new release gets a
new `1.x.y/` folder, so fill it the same way. A family with no files in the folder falls back (step 4); nothing fails.

**CORS.** The sandboxed editor page has no origin of its own, so the browser loads the editor and its fonts as
cross-origin requests. jsreport answers everything under `/docx-editor/` and `/xlsx-editor/` (public files, nothing
secret) with `Access-Control-Allow-Origin: *` and `Cross-Origin-Resource-Policy: cross-origin`. A proxy in front of
jsreport must pass those headers on and forward both paths, the separate `address` too. A content security policy you
add must allow fonts from jsreport's address (and from your `omf` address, if it's elsewhere). With `address`, the page
and its fonts share one origin.

## How it works

The preview response is a small wrapper page that holds the document as data. It frames the editor page, which jsreport
serves at `/open-editors/editor/docx|xlsx`, and hands it the file with `postMessage`. The editor page parses the
document. It is served sandboxed, or on the separate address, so a document that broke the editor could not act with
the Studio session. Studio's Save button asks the wrapper for the edited bytes.

## License

MIT
