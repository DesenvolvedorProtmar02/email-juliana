import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { join } from 'node:path'

const script = fileURLToPath(new URL('./outlook.ps1', import.meta.url))
const powershell = join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe')

export function outlook(mode, data) {
  if (process.platform !== 'win32') return Promise.reject(new Error('O Outlook clássico via COM requer Windows.'))
  return new Promise((resolve, reject) => {
    const child = spawn(powershell, ['-NoLogo', '-NoProfile', '-NonInteractive', '-STA', '-File', script, mode], {
      windowsHide: true,
      stdio: ['pipe', 'pipe', 'pipe'],
    })
    let stdout = ''
    let stderr = ''
    let timedOut = false
    const timer = setTimeout(() => {
      timedOut = true
      child.kill()
    }, mode === 'probe' ? 25000 : 90000)
    child.stdout.setEncoding('utf8').on('data', (chunk) => { stdout += chunk })
    child.stderr.setEncoding('utf8').on('data', (chunk) => { stderr += chunk })
    child.stdin.on('error', () => {
      // If the process closes stdin early, its exit status supplies the cause.
    })
    child.on('error', (error) => {
      clearTimeout(timer)
      reject(error)
    })
    child.on('close', (code) => {
      clearTimeout(timer)
      if (timedOut) {
        reject(Object.assign(new Error('O Outlook não respondeu a tempo. Verifique a pasta Rascunhos antes de retomar.'), { uncertain: mode === 'draft' }))
        return
      }
      let result
      try { result = JSON.parse(stdout.trim()) } catch { /* Diagnose from stderr below. */ }
      if (code === 0 && result?.status) {
        resolve(result)
        return
      }
      const detail = result?.message || stderr.trim() || 'O PowerShell não retornou o resultado esperado.'
      const stage = result?.stage ? ` (${result.stage})` : ''
      const uncertain = mode === 'draft' && (!result || result.stage === 'salvar rascunho')
      reject(Object.assign(new Error(`Falha no Outlook${stage}. ${detail}`), { uncertain }))
    })
    child.stdin.end(data ? JSON.stringify(data) : '')
  })
}
