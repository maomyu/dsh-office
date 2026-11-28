import { mkdir, open, readdir, lstat, rm, rename } from 'node:fs/promises'
import { join } from 'node:path'
import { randomUUID } from 'node:crypto'
import { versionOf } from './workbook.js'

const MAGIC = Buffer.from('DSHOFF01')
const LIMIT = 96 * 1024 * 1024

/** One recoverable undo/redo step, independent of process lifetime. */
export class RecoveryStore {
  constructor(directory, { maxBytes = LIMIT } = {}) { this.directory = directory; this.maxBytes = maxBytes; this.pending = Promise.resolve() }
  async records() {
    await mkdir(this.directory, { recursive: true, mode: 0o700 })
    const entries = []
    for (const name of await readdir(this.directory)) {
      if (!/^[a-f0-9]{64}-[a-f0-9-]+\.history$/u.test(name)) continue
      const path = join(this.directory, name), info = await lstat(path).catch(() => null)
      if (info?.isFile()) entries.push({ path, name, size: info.size, mtime: info.mtimeMs })
    }
    return entries.sort((a, b) => b.mtime - a.mtime)
  }
  save(path, entry, direction, version) {
    const run = this.pending.then(() => this.write(path, entry, direction, version)).catch(error => {
      throw Object.assign(new Error('无法保存恢复备份，本次未修改工作簿；请检查磁盘空间和插件目录权限'), { code:'backup-failed', cause:error })
    })
    this.pending = run.catch(() => {}); return run
  }
  async write(path, entry, direction, version) {
    const meta = Buffer.from(JSON.stringify({ path, direction, version, before: entry.before.length, after: entry.after.length, beforeVersion:versionOf(entry.before), afterVersion:versionOf(entry.after), sheet: entry.sheet, origin: entry.origin, at: entry.at, count: entry.count }))
    const head = Buffer.alloc(12); MAGIC.copy(head); head.writeUInt32LE(meta.length, 8)
    const bytes = Buffer.concat([head, meta, entry.before, entry.after])
    await this.records()
    const final = join(this.directory, `${versionOf(Buffer.from(path))}-${randomUUID()}.history`), temporary = final + '.tmp'
    let handle
    try {
      handle = await open(temporary, 'wx', 0o600); await handle.writeFile(bytes); await handle.sync(); await handle.close(); handle = null
      await rename(temporary, final)
      return final
    } catch (error) {
      throw Object.assign(new Error('无法保存恢复备份，本次未修改工作簿；请检查磁盘空间和插件目录权限'), { code: 'backup-failed', cause: error })
    } finally { if (handle) await handle.close().catch(() => {}); await rm(temporary, { force: true }).catch(() => {}) }
  }
  finish(keep) {
    // Only retire old backups after both the new backup and workbook are saved.
    const run = this.pending.then(async () => {
      const records = await this.records(); records.sort((a,b) => a.path === keep ? -1 : b.path === keep ? 1 : b.mtime - a.mtime)
      let total = 0
      for (const record of records) { total += record.size; if (total > this.maxBytes && record.path !== keep) { await rm(record.path, { force:true }); total -= record.size } }
    })
    this.pending = run.catch(() => {}); return run
  }
  async load(path, version) {
    const prefix = versionOf(Buffer.from(path)) + '-'
    for (const record of await this.records().catch(() => [])) {
      if (!record.name.startsWith(prefix) || record.size < 12 || record.size > 61 * 1024 * 1024) continue
      let handle
      try {
        handle = await open(record.path, 'r'); const head = Buffer.alloc(12); await handle.read(head, 0, 12, 0)
        const length = head.readUInt32LE(8)
        if (!head.subarray(0, 8).equals(MAGIC) || length > 8192 || length + 12 > record.size) continue
        const raw = Buffer.alloc(length); await handle.read(raw, 0, length, 12); const meta = JSON.parse(raw.toString())
        if (meta.path !== path || meta.version !== version || !['undo', 'redo'].includes(meta.direction) || !Number.isSafeInteger(meta.before) || !Number.isSafeInteger(meta.after) || meta.before < 0 || meta.after < 0 || 12 + length + meta.before + meta.after !== record.size) continue
        const data = Buffer.alloc(meta.before + meta.after); let offset = 0
        while (offset < data.length) { const { bytesRead } = await handle.read(data, offset, data.length - offset, 12 + length + offset); if (!bytesRead) throw new Error('incomplete'); offset += bytesRead }
        const entry = { before: data.subarray(0, meta.before), after: data.subarray(meta.before), sheet: meta.sheet, origin: meta.origin, at: meta.at, count: meta.count }
        if (versionOf(entry.before) !== meta.beforeVersion || versionOf(entry.after) !== meta.afterVersion || (meta.direction === 'undo' ? meta.afterVersion : meta.beforeVersion) !== version) continue
        return { version, undo: meta.direction === 'undo' ? [entry] : [], redo: meta.direction === 'redo' ? [entry] : [] }
      } catch { /* A damaged recovery record cannot authorize overwriting a file. */ }
      finally { if (handle) await handle.close().catch(() => {}) }
    }
    return null
  }
}
