import { mkdirSync } from 'node:fs'
import { join } from 'node:path'
import { DatabaseSync } from 'node:sqlite'

export function openHistory(directory) {
  mkdirSync(directory, { recursive: true })
  const db = new DatabaseSync(join(directory, 'historico.sqlite'))
  db.exec(`
    CREATE TABLE IF NOT EXISTS events (
      id INTEGER PRIMARY KEY, time TEXT NOT NULL, type TEXT NOT NULL,
      message TEXT NOT NULL, draft_key TEXT
    );
    CREATE INDEX IF NOT EXISTS events_draft_key ON events(draft_key, id);
  `)
  const insert = db.prepare('INSERT INTO events(time, type, message, draft_key) VALUES (?, ?, ?, ?)')
  const latest = db.prepare(`
    SELECT type, message FROM events WHERE draft_key = ?
    ORDER BY id DESC LIMIT 1
  `)
  const recent = db.prepare('SELECT id, time, type, message FROM events ORDER BY id DESC LIMIT 200')
  return {
    add: (type, message, key = null) => insert.run(new Date().toISOString(), type, message, key),
    latest: (key) => latest.get(key),
    recent: () => recent.all(),
    close: () => db.close(),
  }
}
