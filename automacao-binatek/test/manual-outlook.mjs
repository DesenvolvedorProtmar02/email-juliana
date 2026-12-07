import { fileURLToPath } from 'node:url'
import { importContacts } from '../src/contacts.mjs'
import { outlook } from '../src/outlook.mjs'
import { renderMail, subject } from '../src/template.mjs'

const probe = await outlook('probe')
console.log(`Outlook ${probe.version}. Pasta padrão: ${probe.folder}.`)
const rows = await importContacts(fileURLToPath(new URL('../contatos-teste.xlsx', import.meta.url)))
for (const row of rows) {
  if (row.issues.length) throw new Error(row.issues.join(' '))
  const result = await outlook('verify', {
    key: row.key, email: row.email, subject, html: renderMail(row),
    expectedGreeting: `Olá, ${row.company}, tudo bem?`,
  })
  if (result.status !== 'verified') throw new Error('O COM não confirmou os campos da mensagem.')
  console.log(`Linha ${row.line} verificada em memória: ${row.email}`)
}
console.log(`${rows.length} mensagens verificadas em memória. Nenhum rascunho foi gravado.`)
