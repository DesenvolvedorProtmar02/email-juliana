import { importContacts } from './contacts.mjs'
import { renderMail, subject } from './template.mjs'

function tell(message, status = 400) {
  return Object.assign(new Error(message), { status })
}

export function createWorkflow(history, outlook) {
  let rows = []
  let filename = ''
  let importInProgress = false
  let running = false
  let stopRequested = false
  let message = ''
  let connection = { status: 'unknown' }
  let checkingOutlook

  async function probe() {
    if (checkingOutlook) return checkingOutlook
    connection = { status: 'checking' }
    checkingOutlook = (async () => {
      try {
        connection = await outlook('probe')
        if (connection.status !== 'ready') throw new Error('O Outlook não confirmou o acesso à pasta Rascunhos.')
        history.add('outlook', `Outlook ${connection.version} conectado à pasta ${connection.folder}.`)
      } catch (error) {
        connection = { status: 'error', message: error.message }
        history.add('error', error.message)
      } finally {
        checkingOutlook = undefined
      }
      return connection
    })()
    return checkingOutlook
  }

  async function load(input, name) {
    if (running || importInProgress) throw tell('Aguarde a operação atual antes de carregar outra planilha.', 409)
    importInProgress = true
    try {
      const imported = await importContacts(input)
      for (const row of imported) {
        row.status = row.issues.length ? 'invalid' : 'pending'
        if (row.issues.length) {
          history.add('validation', `Linha ${row.line} (${row.company || 'sem empresa'}): ${row.issues.join(' ')}`)
          continue
        }
        const prior = history.latest(row.key)
        if (prior?.type === 'processed') row.status = 'processed'
        if (prior?.type === 'draft-error' || prior?.type === 'attempt') {
          row.status = 'error'
          row.failure = prior.type === 'attempt'
            ? 'A gravação anterior ficou sem confirmação. A próxima tentativa consultará o Outlook.'
            : prior.message
        }
      }
      history.add('import', `${name}: ${imported.length} destinatário(s) carregado(s).`)
      rows = imported
      filename = name
      message = 'Planilha carregada.'
    } catch (error) {
      history.add('error', `${name}: ${error.message}`)
      throw tell(error.message)
    } finally {
      importInProgress = false
    }
  }

  async function processBatch(queue) {
    let created = 0
    let existing = 0
    let failed = 0
    try {
      if ((await probe()).status !== 'ready') {
        message = connection.message
        return
      }
      for (const row of queue) {
        if (stopRequested) break
        row.status = 'processing'
        row.failure = undefined
        history.add('attempt', `Gravação iniciada para ${row.email}.`, row.key)
        try {
          const result = await outlook('draft', { key: row.key, email: row.email, subject, html: renderMail(row) })
          if (!['created', 'existing'].includes(result.status) || !result.entryId) {
            throw Object.assign(new Error('O Outlook não confirmou a gravação.'), { uncertain: true })
          }
          const outcome = result.status === 'created' ? 'Rascunho criado' : 'Rascunho existente localizado'
          history.add('processed', `${outcome} para ${row.company} (${row.email}).`, row.key)
          row.status = 'processed'
          if (result.status === 'created') created += 1
          else existing += 1
        } catch (error) {
          row.status = 'error'
          row.failure = error.message
          failed += 1
          history.add('draft-error', `${row.email}: ${error.message}`, row.key)
          if (error.uncertain) stopRequested = true
        }
      }
      const label = stopRequested ? 'Processamento interrompido' : 'Processamento concluído'
      message = `${label}. Criados: ${created}. Existentes: ${existing}. Falhas: ${failed}.`
      history.add(stopRequested ? 'stop' : 'batch', message)
    } catch (error) {
      for (const row of queue.filter((item) => item.status === 'processing')) {
        row.status = 'error'
        row.failure = 'A gravação ficou sem confirmação no histórico. Confira a pasta Rascunhos.'
      }
      message = `Processamento interrompido. ${error.message}`
      console.error(message)
    } finally {
      running = false
    }
  }

  function start() {
    if (running || importInProgress) throw tell('Já existe uma operação em andamento.', 409)
    const queue = rows.filter((row) => ['pending', 'error'].includes(row.status))
    if (!queue.length) throw tell('Carregue uma planilha com destinatários válidos e pendentes.')
    history.add('batch', `Processamento iniciado para ${queue.length} destinatário(s).`)
    running = true
    stopRequested = false
    message = 'Verificando o Outlook clássico…'
    void processBatch(queue)
  }

  function stop() {
    if (!running || stopRequested) return
    stopRequested = true
    message = 'Interrupção solicitada. A operação em curso pode terminar.'
    history.add('stop', message)
  }

  function state() {
    const counts = { processed: 0, pending: 0, errors: 0 }
    for (const row of rows) {
      if (row.status === 'processed') counts.processed += 1
      else if (['invalid', 'error'].includes(row.status)) counts.errors += 1
      else counts.pending += 1
    }
    return { rows, filename, running, stopRequested, message, connection, counts, subject, history: history.recent() }
  }

  function preview(line) {
    const row = rows.find((item) => item.line === line)
    if (!row) throw tell('Destinatário não encontrado.', 404)
    return renderMail(row)
  }

  return { load, start, stop, state, preview, probe }
}
