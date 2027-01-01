// html-webpack-plugin needs html-minifier-terser (no patched release) and an old domutils (through pretty-error), so
// in this repo's dev install it is replaced by this file. @jsreport/studio-dev only passes it on to builds that make
// HTML pages, which this repo's studio build doesn't. Users' jsreport installs are not affected by this override
module.exports = class HtmlWebpackPlugin {
  constructor () {
    throw new Error('html-webpack-plugin is replaced by a stand-in in this repo: see tools/html-webpack-plugin')
  }
}
