import { createServer } from 'node:http'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { openHistory } from './history.mjs'
import { outlook } from './outlook.mjs'
import { createWorkflow } from './workflow.mjs'

const host = '127.0.0.1'
const port = Number(process.env.BINATEK_PORT ?? 3030)
const root = new URL('../', import.meta.url)
const sample = new URL('contatos-teste.xlsx', root)
const staticFiles = new Map([
  ['/', ['public/index.html', 'text/html; charset=utf-8']],
  ['/app.js', ['public/app.js', 'text/javascript; charset=utf-8']],
  ['/style.css', ['public/style.css', 'text/css; charset=utf-8']],
  ['/contatos-teste.xlsx', ['contatos-teste.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet']],
])
const pagePolicy = "default-src 'none'; script-src 'self'; style-src 'self'; connect-src 'self'; frame-src 'self'; form-action 'none'; base-uri 'none'; frame-ancestors 'none'"
const previewPolicy = "default-src 'none'; img-src https://raw.githubusercontent.com; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'; sandbox"
const maxUpload = 4 * 1024 * 1024
const history = openHistory(process.env.BINATEK_DATA_DIR || fileURLToPath(new URL('dados-locais/', root)))
const flow = createWorkflow(history, outlook)

async function fileBody(req) {
  if (!req.headers['content-length'] || Number(req.headers['content-length']) > maxUpload) {
    throw Object.assign(new Error('Envie um arquivo .xlsx de até 4 MB.'), { status: 413 })
  }
  const chunks = []
  let bytes = 0
  for await (const chunk of req) {
    bytes += chunk.length
    if (bytes > maxUpload) throw Object.assign(new Error('Arquivo acima de 4 MB.'), { status: 413 })
    chunks.push(chunk)
  }
  return Buffer.concat(chunks)
}

function json(res, status, payload) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' })
  res.end(JSON.stringify(payload))
}

const server = createServer(async (req, res) => {
  res.setHeader('Cache-Control', 'no-store')
  res.setHeader('X-Content-Type-Options', 'nosniff')
  res.setHeader('Referrer-Policy', 'no-referrer')
  res.setHeader('Cross-Origin-Resource-Policy', 'same-origin')
  const authority = `${host}:${server.address().port}`
  if (req.headers.host !== authority) return json(res, 403, { error: 'Abra o endereço local indicado no terminal.' })
  const url = new URL(req.url, `http://${authority}`)
  const path = url.pathname

  try {
    if (req.method === 'GET') {
      if (path === '/api/state') return json(res, 200, flow.state())
      if (path === '/api/preview') {
        const html = flow.preview(Number(url.searchParams.get('line')))
        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8', 'Content-Security-Policy': previewPolicy })
        return res.end(html)
      }
      if (staticFiles.has(path)) {
        const [file, type] = staticFiles.get(path)
        const body = readFileSync(new URL(file, root))
        res.writeHead(200, { 'Content-Type': type, 'Content-Security-Policy': pagePolicy })
        return res.end(body)
      }
    }
    if (req.method === 'POST') {
      const otherOrigin = req.headers.origin && req.headers.origin !== `http://${authority}`
      if (otherOrigin || req.headers['x-binatek-local'] !== '1') {
        return json(res, 403, { error: 'Abra a interface local para executar esta operação.' })
      }
      if (path === '/api/import') {
        const name = url.searchParams.get('name') ?? ''
        if (!/^[^/\\\x00-\x1f]{1,250}\.xlsx$/i.test(name)) return json(res, 400, { error: 'Selecione um arquivo .xlsx.' })
        await flow.load(await fileBody(req), name)
        return json(res, 200, flow.state())
      }
      if (path === '/api/sample') {
        await flow.load(readFileSync(sample), 'contatos-teste.xlsx')
        return json(res, 200, flow.state())
      }
      if (path === '/api/start') {
        flow.start()
        return json(res, 202, flow.state())
      }
      if (path === '/api/stop') {
        flow.stop()
        return json(res, 200, flow.state())
      }
      if (path === '/api/outlook') {
        await flow.probe()
        return json(res, 200, flow.state())
      }
    }
    return json(res, 404, { error: 'Endereço não encontrado.' })
  } catch (error) {
    if (!error.status) console.error(error)
    if (!res.destroyed) return json(res, error.status || 500, { error: error.status ? error.message : 'Falha local. Consulte o terminal.' })
  }
})

server.on('error', (error) => {
  if (error.code === 'EADDRINUSE') console.error(`A porta ${port} está em uso. Feche a instância anterior ou escolha BINATEK_PORT.`)
  else console.error(error)
  process.exitCode = 1
})
server.listen(port, host, () => {
  console.log(`Binatek em http://${host}:${server.address().port}`)
})
