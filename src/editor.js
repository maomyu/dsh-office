import { randomUUID } from 'node:crypto'
import { open, readFile, realpath, rename, rm, stat } from 'node:fs/promises'
import { basename, dirname, extname, isAbsolute, join, relative, sep } from 'node:path'
import { Workbook, versionOf } from './workbook.js'
import { parseRange, rangeRefs } from './refs.js'
import { RecoveryStore } from './recovery.js'

const fail = (message, code, status = 400) => Object.assign(new Error(message), { code, status })
const inside = (parent, path) => { const r = relative(parent, path); return r === '' || (!r.startsWith('..' + sep) && r !== '..' && !isAbsolute(r)) }

/** State shared by browser commands and agent tools; every write uses the same queue and history. */
export class Editor {
  constructor({ fs, policy, writableRoots, historyDir, maxHistoryBytes = 96 * 1024 * 1024 } = {}) {
    this.fs = fs; this.policy = policy; this.writableRoots = writableRoots; this.maxHistoryBytes = maxHistoryBytes
    this.recovery = historyDir ? new RecoveryStore(historyDir) : null
    this.queues = new Map(); this.history = new Map(); this.cache = new Map(); this.selections = new Map(); this.active = null
  }
  async locate(path, signal) {
    if (typeof path !== 'string' || !path || !isAbsolute(path) || path.includes('\0')) throw fail('请提供 .xlsx 文件的绝对路径', 'bad-path')
    if (extname(path).toLowerCase() !== '.xlsx') throw fail('这个版本只编辑 .xlsx 文件', 'bad-type', 415)
    const target = await this.fs.resolve(path, { signal }); const info = await this.fs.stat(target, signal)
    if (!info || info.type !== 'file') throw fail('找不到这个工作簿', 'not-found', 404)
    if (!Number.isSafeInteger(info.size) || info.size > 30 * 1024 * 1024) throw fail('工作簿超过 30 MB，请拆分后再打开', 'too-large', 413)
    if (typeof this.fs.processPath !== 'function') throw fail('当前宿主不支持安全的二进制文件保存', 'unsupported-host', 501)
    const canonical = await realpath(this.fs.processPath(target))
    if (extname(canonical).toLowerCase() !== '.xlsx') throw fail('文件目标不是 .xlsx', 'bad-type', 415)
    return { path: canonical, target, info }
  }
  async assertWritable(path, session) {
    const policy = this.policy?.resolve?.(session ? { session } : {})
    if (!policy) { if (this.fs.sandboxMode) throw fail('无法核对宿主文件写入权限', 'FS_SANDBOX_DENIED', 403); return }
    if (policy.mode === 'danger-full-access') return
    if (policy.mode === 'read-only') throw fail('当前 DSH 文件权限是只读，请在宿主切换为可写模式', 'FS_SANDBOX_DENIED', 403)
    const roots = this.writableRoots ? this.writableRoots(policy) : [policy.workspaceRoot, ...(policy.additionalWritableRoots || [])].filter(Boolean)
    for (const root of roots) { let canonical; try { canonical = await realpath(root) } catch { continue }; if (inside(canonical, path)) return }
    throw fail('这个文件不在当前会话允许写入的工作区内', 'FS_SANDBOX_DENIED', 403)
  }
  serial(path, fn) {
    const run = (this.queues.get(path) || Promise.resolve()).then(fn, fn)
    const tail = run.catch(() => {}).finally(() => { if (this.queues.get(path) === tail) this.queues.delete(path) })
    this.queues.set(path, tail); return run
  }
  async bytes(target, info, signal) {
    signal?.throwIfAborted?.()
    if (this.fs.readByteRange) return Buffer.from(await this.fs.readByteRange(target, { offset: 0, length: info.size }, signal))
    return readFile(this.fs.processPath(target), { signal })
  }
  track(path, version) {
    const h = this.history.get(path)
    if (h && h.version !== version) this.history.delete(path)
    return this.history.get(path) || { undo: [], redo: [], version }
  }
  view(path, bytes, name, range) {
    const version = versionOf(bytes); let cached = this.cache.get(path)
    if (!cached || cached.version !== version) {
      cached = { version, workbook: new Workbook(bytes) }; this.cache.set(path, cached)
      if (this.cache.size > 5) this.cache.delete(this.cache.keys().next().value)
    }
    const h = this.track(path, version)
    return { path, version, ...cached.workbook.read(name, range), canUndo: h.undo.length > 0, canRedo: h.redo.length > 0, selection: this.selections.get(path) || null }
  }
  async restore(path, version) {
    if (this.history.get(path)?.version === version) return
    this.history.delete(path)
    const recovered = await this.recovery?.load(path, version)
    if (recovered) { this.history.set(path, recovered); this.trimHistory(recovered) }
  }
  async read(path, { sheet, range, knownVersion, signal } = {}) {
    const located = await this.locate(path, signal)
    // Reads join the write queue: an older read cannot erase newer undo history.
    return this.serial(located.path, async () => {
      const fresh = await this.locate(located.path, signal), bytes = await this.bytes(fresh.target, fresh.info, signal), version = versionOf(bytes)
      await this.restore(located.path, version)
      if (knownVersion === version) return { unchanged: true, version }
      return this.view(located.path, bytes, sheet, range)
    })
  }
  async select(path, { sheet, range = 'A1', signal } = {}) {
    parseRange(range); const located = await this.locate(path, signal)
    const data = await this.read(located.path, { sheet, range, signal })
    const selection = { path: located.path, sheet: data.name, range, at: Date.now() }
    this.selections.set(located.path, selection); this.active = located.path
    return selection
  }
  async selection(path, signal) {
    const chosen = path ? (await this.locate(path, signal)).path : this.active
    if (!chosen || !this.selections.has(chosen)) throw fail('尚未选中表格区域，请在右侧打开 .xlsx 并选中单元格，或提供文件路径和范围', 'no-selection')
    const selection = this.selections.get(chosen)
    rangeRefs(selection.range, 10000)
    return { selection, ...await this.read(chosen, { ...selection, signal }) }
  }
  async replace(path, bytes, expectedVersion, signal) {
    const before = await stat(path); const temp = join(dirname(path), `.${basename(path)}.${randomUUID()}.tmp`); let handle
    try {
      handle = await open(temp, 'wx', before.mode & 0o777)
      await handle.chmod(before.mode & 0o777); await handle.writeFile(bytes); await handle.sync(); await handle.close(); handle = null
      signal?.throwIfAborted?.()
      const now = await stat(path)
      if (now.ino !== before.ino || now.dev !== before.dev || versionOf(await readFile(path)) !== expectedVersion) throw fail('文件刚被别处修改，本次编辑未覆盖它。请重新读取后再改', 'stale-version', 409)
      await rename(temp, path)
    } finally { if (handle) await handle.close().catch(() => {}); await rm(temp, { force: true }).catch(() => {}) }
  }
  trimHistory(h) {
    while (h.undo.length > 30) h.undo.shift()
    let total = () => [...this.history.values()].reduce((sum, item) => sum + [...item.undo, ...item.redo].reduce((n, entry) => n + entry.before.length + entry.after.length, 0), 0)
    while (total() > this.maxHistoryBytes) { const entry = [...this.history.values()].find(item => item.undo.length || item.redo.length); if (!entry) break; if (entry.undo.length) entry.undo.shift(); else entry.redo.shift() }
  }
  async command(path, { op = 'edit', sheet, edits, expectedVersion, signal, session, origin = 'manual' } = {}) {
    const located = await this.locate(path, signal)
    return this.serial(located.path, async () => {
      await this.assertWritable(located.path, session)
      const fresh = await this.locate(located.path, signal); const before = await this.bytes(fresh.target, fresh.info, signal); const version = versionOf(before)
      if (expectedVersion && version !== expectedVersion) throw fail('文件已被别处修改，请读取最新内容再编辑', 'stale-version', 409)
      await this.restore(located.path, version)
      const h = this.track(located.path, version); let after; let changes = []; let entry
      if (op === 'edit') {
        const wb = new Workbook(before); changes = wb.apply(sheet, edits); after = wb.toBuffer()
        entry = { before, after, sheet: wb.sheet(sheet).name, origin, at: Date.now(), count: edits.length }
      } else if (op === 'undo' || op === 'redo') {
        const stack = op === 'undo' ? h.undo : h.redo; entry = stack.at(-1)
        if (!entry) throw fail(op === 'undo' ? '没有与当前文件版本匹配的可撤销修改' : '没有可重做的修改', 'no-history')
        after = op === 'undo' ? entry.before : entry.after
      } else throw fail('无法识别这个编辑操作', 'bad-op')
      await this.assertWritable(located.path, session)
      const recovery = await this.recovery?.save(located.path, entry, op === 'undo' ? 'redo' : 'undo', versionOf(after))
      try { await this.replace(located.path, after, version, signal) }
      catch (error) { if (recovery) await rm(recovery, { force:true }).catch(() => {}); throw error }
      // A cleanup error cannot turn an already committed save into an apparent failure.
      if (recovery) await this.recovery.finish(recovery).catch(() => {})
      if (op === 'edit') { h.undo.push(entry); h.redo = [] } else if (op === 'undo') { h.undo.pop(); h.redo.push(entry) } else { h.redo.pop(); h.undo.push(entry) }
      h.version = versionOf(after); this.history.set(located.path, h); this.trimHistory(h)
      return { ...this.view(located.path, after, sheet || entry.sheet), changes, operation: op }
    })
  }
}
