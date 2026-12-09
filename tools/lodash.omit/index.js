// lodash.omit 4.5.0 has no patched release (prototype pollution fixed in lodash 4.18.0), so in this repo's dev
// install it is replaced by lodash's own omit. Users' jsreport installs are not affected by this override
module.exports = require('lodash/omit')
