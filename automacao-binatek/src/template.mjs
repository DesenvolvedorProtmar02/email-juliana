import { readFileSync } from 'node:fs'

const source = readFileSync(new URL('../templates/email.html', import.meta.url))
const template = new TextDecoder('utf-8', { fatal: true }).decode(source)
const tokens = /\[(NOME|QUEM USA|RESPONSÁVEL|USO)\]/g
export const subject = template.match(/<title>([^<]+)<\/title>/)?.[1]?.trim()
const expected = ['NOME', 'QUEM USA', 'RESPONSÁVEL', 'USO']
const present = new Set([...template.matchAll(tokens)].map((match) => match[1]))
if (!subject || expected.some((key) => !present.has(key))) {
  throw new Error('O HTML precisa conter o título e as quatro variáveis de personalização.')
}

const entities = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }
export function renderMail(row) {
  return template.replace(tokens, (_, key) => row.variables[key].replace(/[&<>"']/g, (char) => entities[char]))
}
