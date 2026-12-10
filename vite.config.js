import crypto from 'node:crypto'
import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

const BASE_SECURITY_HEADERS = {
  'X-Frame-Options': 'DENY',
  'X-Content-Type-Options': 'nosniff',
  'Referrer-Policy': 'no-referrer',
  'Permissions-Policy': 'camera=(), microphone=(), geolocation=()',
  'Cross-Origin-Opener-Policy': 'same-origin',
}

function buildCsp({ scriptExtras = [], styleExtras = [], includeFrameAncestors = true } = {}) {
  const scriptSrc = ["'self'", ...scriptExtras, "'wasm-unsafe-eval'", 'blob:'].join(' ')
  const styleSrc = ["'self'", ...styleExtras].join(' ')
  const directives = [
    "default-src 'self'",
    `script-src ${scriptSrc}`,
    "worker-src 'self' blob:",
    `style-src ${styleSrc}`,
    "img-src 'self' blob: data:",
    "font-src 'self' data:",
    "connect-src 'self'",
    "object-src 'none'",
    "base-uri 'self'",
    "form-action 'none'",
  ]
  if (includeFrameAncestors) {
    directives.push("frame-ancestors 'none'")
  }
  return `${directives.join('; ')};`
}

function devSecurityCspPlugin() {
  const inlineScriptHashes = new Set()

  return {
    name: 'flex-dev-security-headers',
    apply: 'serve',
    configureServer(server) {
      server.middlewares.use((_req, res, next) => {
        for (const [key, value] of Object.entries(BASE_SECURITY_HEADERS)) {
          res.setHeader(key, value)
        }
        const applyCsp = () => {
          if (!res.headersSent) {
            res.setHeader(
              'Content-Security-Policy',
              buildCsp({
                scriptExtras: [...inlineScriptHashes],
                styleExtras: ["'unsafe-inline'"],
                includeFrameAncestors: true,
              })
            )
          }
        }
        const origWriteHead = res.writeHead.bind(res)
        res.writeHead = (...args) => {
          applyCsp()
          return origWriteHead(...args)
        }
        const origEnd = res.end.bind(res)
        res.end = (...args) => {
          applyCsp()
          return origEnd(...args)
        }
        next()
      })
    },
    transformIndexHtml: {
      order: 'post',
      handler(html) {
        const scriptRegex = /<script\b(?![^>]*\bsrc=)[^>]*>([\s\S]*?)<\/script>/gi
        for (const match of html.matchAll(scriptRegex)) {
          const body = match[1]
          if (body && body.trim()) {
            const digest = crypto.createHash('sha256').update(body, 'utf8').digest('base64')
            inlineScriptHashes.add(`'sha256-${digest}'`)
          }
        }
        // In dev server mode, CSP is delivered via the HTTP response header (with frame-ancestors).
        return html.replace(/<meta\s+http-equiv=["']Content-Security-Policy["'][^>]*>\s*/i, '')
      },
    },
  }
}

export default defineConfig({
  base: './',
  plugins: [react(), devSecurityCspPlugin()],
  server: {
    headers: BASE_SECURITY_HEADERS,
  },
  preview: {
    headers: {
      ...BASE_SECURITY_HEADERS,
      'Content-Security-Policy': buildCsp({ includeFrameAncestors: true }),
    },
  },
})
