# Changelog

All notable changes to this extension. Versions follow [semantic versioning](https://semver.org/): while it is 0.x, a
minor version may change settings.

## 0.2.0 (2026-12-09)

- **open-docx-editor and open-xlsx-editor 0.9.4.**
- **The editor's own Save** in an asset preview: File > Save, the editor's Save button and Ctrl+S write the file back
  to the asset through Studio. The editor shows Saving..., marks the file saved, or shows why it could not be saved.
  Studio's **Save edits** button runs the same Save. The extension's own Ctrl+S handler is gone. docx File > Create a
  Copy and xlsx Save As still download a new file.
- **xlsx charts** (open-xlsx-editor 0.9.4): chart values from the cells jsreport filled rather than the template's
  cached values, axis number formats (dates, currency), reversed category order, and rotated category labels.
- **Release workflow**: tests and publishing in separate jobs; `npm ci` from a committed lockfile.

## 0.1.0 (2026-12-09)

First release, for jsreport 4.x with open-docx-editor 0.9.3 and open-xlsx-editor 0.9.3.

- **Report previews**: Studio's preview of a docx or xlsx report (docx, xlsx, html-to-xlsx and other `@jsreport/office`
  recipes) opens in the editor, read-only, in place of Office Online. pptx stays on Office Online.
  `options.openEditors: false` on a request keeps Office Online for that run.
- **Asset previews**: a `.docx` / `.xlsx` asset, also when shown on a template's tab, opens in an editable editor.
  The **Save edits** toolbar button, or Ctrl+S in the editor, writes the edited file back to the asset through
  Studio, so jsreport's version control records it like any other change.
- **Settings** per type (`docx`, `xlsx`) and per kind (`report`, `asset`): ribbon, theme, features, read-only,
  author, locale and more; `false` keeps Office Online for a type.
- **Fonts**: the stand-in fonts (Carlito, Caladea, Liberation) served by jsreport for both editors; open-metric-fonts
  served by jsreport for both (`fonts.omf: 'local'`), filled once from their GitHub release with pinned SHA-256
  checks (`omfDownload`). Nothing is fetched from outside the server unless configured.
- **Security**: the document is shown on a sandboxed page, or on a separate preview address (`address`); the preview
  pages carry a strict Content-Security-Policy; asset previews go through jsreport's authorization; links in a
  document open only after the user agrees; Studio accepts a save only from that asset's own preview frame.
