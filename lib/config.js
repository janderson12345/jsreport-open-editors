// Settings shared by the server (main.js) and the render worker (worker.js).

const HOST_CHARS = 'abcdefghijklmnopqrstuvwxyz0123456789.-'
const DEFAULT_MAX_BYTES = 50 * 1024 * 1024

// the biggest document shown in the editor (the wrapper page carries it inline); bigger ones are returned plain
function maxBytes (options) {
  const n = Number(options.maxBytes)
  return Number.isFinite(n) && n > 0 ? n : DEFAULT_MAX_BYTES
}

function isSandboxed (options) {
  return options.sandbox !== false && options.sandbox !== 'false'
}

// an http(s) origin with a plain host name or IP: nothing a CSP header or a postMessage target could misread
function isStrictOrigin (value) {
  if (typeof value !== 'string') {
    return false
  }

  try {
    const url = new URL(value)
    const host = url.hostname.toLowerCase()
    const ipv6 = host.startsWith('[') && host.endsWith(']') && [...host.slice(1, -1)].every((c) => '0123456789abcdef:.'.includes(c))
    const name = host.length > 0 && [...host].every((c) => HOST_CHARS.includes(c))

    return (url.protocol === 'http:' || url.protocol === 'https:') && url.origin === value && (ipv6 || name)
  } catch (e) {
    return false
  }
}

// extensions.open-editors.address: the address browsers load the editor page from. jsreport serves it itself, plain
// http, on addressPort (default: the port in the address) and addressHost (default: this machine only, 127.0.0.1;
// '0.0.0.0' in a container). An https address needs a proxy in front that forwards to addressPort.
// Use another domain than Studio's: an address on Studio's host or a sibling subdomain is the same site.
function parseAddress (options, logger) {
  if (options.address == null || options.address === '') {
    return null
  }

  const off = (why) => {
    logger.warn(`extensions.open-editors.address "${options.address}": ${why}; the editor stays on Studio's address`)
    return null
  }

  let url

  try {
    url = new URL(String(options.address))
  } catch (e) {
    return off('not a URL')
  }

  if ((url.protocol !== 'http:' && url.protocol !== 'https:') || !isStrictOrigin(url.origin)) {
    return off('must be an http or https address with a plain host name')
  }

  const portSet = options.addressPort != null && options.addressPort !== ''

  if (url.protocol === 'https:' && !portSet) {
    return off('jsreport serves it as plain http, so an https address needs a proxy in front and addressPort')
  }

  const port = portSet ? Number(options.addressPort) : Number(url.port || 80)

  if (!Number.isInteger(port) || port <= 0 || port > 65535) {
    return off(`addressPort "${options.addressPort}" is not a port`)
  }

  return {
    url: url.origin,
    port,
    host: options.addressHost != null && options.addressHost !== '' ? String(options.addressHost) : (url.hostname === '[::1]' ? '::1' : '127.0.0.1')
  }
}

// the ports Studio listens on, as jsreport-express resolves them (httpPort, httpsPort, PORT or 5488)
function studioPorts (options) {
  const ports = [options.httpPort, options.httpsPort, process.env.PORT].filter((p) => p != null && p !== '').map(Number)

  return ports.length > 0 ? ports : [5488]
}

// the origin the editor page's messages come from: the address, 'null' when it is sandboxed (opaque), else the
// server's own (base: its address as the request gave it); null when not known
function editorOrigin (options, address, base) {
  if (address != null) {
    return address.url
  }

  if (isSandboxed(options)) {
    return 'null'
  }

  try {
    return new URL(base).origin
  } catch (e) {
    return null
  }
}

module.exports = { maxBytes, isSandboxed, isStrictOrigin, parseAddress, studioPorts, editorOrigin }
