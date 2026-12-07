import { test } from 'node:test'
import assert from 'node:assert/strict'
import { mkdtempSync, readFileSync, unlinkSync, rmdirSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { setTimeout as delay } from 'node:timers/promises'
import { importContacts, parseContacts, validEmail } from '../src/contacts.mjs'
import { openHistory } from '../src/history.mjs'
import { renderMail, subject } from '../src/template.mjs'
import { createWorkflow } from '../src/workflow.mjs'

const sample = readFileSync(new URL('../contatos-teste.xlsx', import.meta.url))
const headers = ['Empresa', 'Telefone', 'Plano', 'E-mail de teste', 'Nome', 'Quem usa', 'Responsável', 'Uso']

test('lê os seis contatos e gera seis HTMLs UTF-8 distintos com o modelo original', async () => {
  const rows = await importContacts(sample)
  assert.deepEqual(rows.map(({ company, phone, plan }) => [company, phone, plan]), [
    ['JC ENGENHARIA E MANUTENCAO LTDA', '(13) 99640-3737', 'Prata'],
    ['AMPLA SOLUCOES EM ENGENHARIA LTDA', '(62) 98533-0770', 'Bronze'],
    ['JC ALVES ENGENHARIA LTDA', '(49) 99188-0984', 'Bronze'],
    ['PAULO AMORIM DE SOUZA LTDA', '(11) 94774-1226', 'Bronze'],
    ['ELTON JOHN SPRIAFICO', '(19) 99710-5497', 'Bronze'],
    ['Jailson de Souza Valente', '(16) 99754-6334', 'Bronze'],
  ])
  assert.equal(subject, 'O NR-12 Software agora é Binatek, e vem aí a Bina')
  const htmls = rows.map((row, index) => {
    assert.deepEqual(row.issues, [])
    assert.equal(row.email, `contato-${index + 1}@binatek.invalid`)
    const html = renderMail(row)
    for (const expected of [`Olá, ${row.company}, tudo bem?`, 'que sua equipe usa', 'Equipe Comercial Binatek vai te procurar',
      'utilização do sistema na empresa', 'agora é Binatek', 'com você', '<meta charset="UTF-8">', '@media only screen',
      'bina-natal.gif', 'botao-whatsapp.png', 'https://wa.me/', 'mailto:privacidade@binatek.com.br', 'role="presentation"']) {
      assert.ok(html.includes(expected), expected)
    }
    assert.doesNotMatch(html, /\[(NOME|QUEM USA|RESPONSÁVEL|USO)\]|OlÃ¡|vocÃª|\uFFFD|<script\b|data:image/)
    return html
  })
  assert.equal(new Set(htmls).size, 6)
})

test('substitui os quatro campos personalizados e escapa caracteres no HTML', () => {
  const [row] = parseContacts([
    headers,
    ['Empresa teste', '0000', 'Teste', 'um@binatek.invalid', 'A & B <C>', 'a direção', 'Ana "Teste"', 'uso específico'],
  ])
  const html = renderMail(row)
  for (const expected of ['A &amp; B &lt;C&gt;', 'a direção usa', 'Ana &quot;Teste&quot; vai', 'combina com uso específico']) {
    assert.ok(html.includes(expected), expected)
  }
})

test('marca campos vazios, endereços inválidos, domínio não reservado e ambos os duplicados', () => {
  const rows = parseContacts([
    headers,
    ['A', '123', 'Teste', ' DUP@binatek.invalid '],
    ['B', '456', 'Teste', 'dup@BINATEK.invalid'],
    ['C', '', '', 'errado..x@binatek.invalid'],
    ['', '789', 'Teste', ''],
    ['D', '456', 'Teste', 'teste@example.com'],
  ])
  for (const row of rows.slice(0, 2)) assert.match(row.issues.join(' '), /duplicado nas linhas 2, 3/)
  assert.equal(rows[0].key, rows[1].key)
  assert.deepEqual(rows[2].issues, ['Telefone em branco.', 'Plano em branco.', 'Endereço de e-mail inválido.'])
  assert.deepEqual(rows[3].issues, ['Empresa em branco.', 'E-mail em branco.'])
  assert.match(rows[4].issues[0], /domínio \.invalid/)
  assert.ok(validEmail('teste+2@binatek.invalid'))
  assert.ok(!validEmail('nome@-binatek.invalid'))
  assert.throws(() => parseContacts([['Empresa', 'Telefone']]), /Colunas obrigatórias/)
  assert.throws(() => parseContacts([[...headers, 'Email']]), /Coluna repetida/)
})

test('interrompe entre contatos, reabre histórico e evita recriação em nova sessão', { timeout: 5000 }, async () => {
  const directory = mkdtempSync(join(tmpdir(), 'binatek-app-test-'))
  let history = openHistory(directory)
  const ready = { status: 'ready', version: 'teste', folder: 'Rascunhos' }
  try {
    let handleFirst
    const started = new Promise((resolve) => { handleFirst = resolve })
    const first = createWorkflow(history, async (mode, data) => {
      if (mode === 'probe') return ready
      await new Promise((release) => handleFirst({ data, release }))
      return { status: 'created', entryId: 'simulado-1' }
    })
    await first.load(sample, 'contatos-teste.xlsx')
    first.start()
    assert.throws(() => first.start(), /operação em andamento/)
    const { data, release } = await started
    assert.equal(first.preview(3), data.html)
    first.stop()
    release()
    while (first.state().running) await delay(5)
    assert.deepEqual(first.state().counts, { processed: 1, pending: 5, errors: 0 })
    history.close()
    history = openHistory(directory)
    const calls = []
    const second = createWorkflow(history, async (mode, item) => {
      if (mode === 'probe') return ready
      calls.push(item.email)
      if (item.email.startsWith('contato-2@')) throw new Error('Falha de teste')
      return { status: 'existing', entryId: 'simulado-2' }
    })
    await second.load(sample, 'contatos-teste.xlsx')
    assert.equal(second.state().counts.processed, 1)
    second.start()
    while (second.state().running) await delay(5)
    assert.equal(calls.length, 5)
    assert.ok(!calls.includes(data.email))
    assert.deepEqual(second.state().counts, { processed: 5, pending: 0, errors: 1 })
    assert.ok(second.state().history.some(({ type, message }) => type === 'draft-error' && message.includes('Falha de teste')))
  } finally {
    history.close()
    unlinkSync(join(directory, 'historico.sqlite'))
    rmdirSync(directory)
  }
})
