// Copied from ds-bot/src/office/zip.js (Apache-2.0, same author) for this spike. A real Office plugin shares one copy.
// Minimal ZIP reader/writer for OOXML packages (node:zlib only). Reads stored and
// deflate members through the central directory (so data descriptors are handled);
// zip64 is rejected with a clear error. Writes keep unchanged members' compressed
// bytes as they were; [Content_Types].xml always goes first.
import { deflateRawSync, inflateRawSync } from 'node:zlib'

const EOCD = 0x06054b50, CDIR = 0x02014b50, LOCAL = 0x04034b50

function fail(message) { const error = new Error(message); error.code = 'zip'; throw error }

/**
 * Read all members of a ZIP file.
 * @param {Buffer} buf
 * @returns {{ name: string, data: Buffer, raw: Buffer, method: number }[]} members in archive order;
 *   `raw` is the compressed member data as stored.
 */
export function readZip(buf) {
  if (buf.length > 30 * 1024 * 1024) fail('工作簿超过 30 MB')
  // Validation and inflation consume this one strict directory, never a second scan.
  let eocd = -1
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 22 - 65535); i--) {
    if (buf.readUInt32LE(i) === EOCD && i + 22 + buf.readUInt16LE(i + 20) === buf.length) { eocd = i; break }
  }
  if (eocd < 0) fail('不是完整的 Excel 文件（ZIP 目录缺失）')
  const count = buf.readUInt16LE(eocd + 10), cdSize = buf.readUInt32LE(eocd + 12), cdStart = buf.readUInt32LE(eocd + 16)
  if (count === 0xffff || cdSize === 0xffffffff || cdStart === 0xffffffff) fail('暂不支持 ZIP64 工作簿')
  if (count > 10000 || buf.readUInt16LE(eocd + 4) || buf.readUInt16LE(eocd + 6) || buf.readUInt16LE(eocd + 8) !== count || cdStart + cdSize !== eocd) fail('工作簿压缩目录损坏或不支持分卷')
  const entries = [], names = new Set(), spans = []; let cdOff = cdStart, expanded = 0
  for (let i = 0; i < count; i++) {
    if (cdOff + 46 > eocd || buf.readUInt32LE(cdOff) !== CDIR) fail('工作簿压缩目录损坏')
    const flags = buf.readUInt16LE(cdOff + 8), method = buf.readUInt16LE(cdOff + 10), crc = buf.readUInt32LE(cdOff + 16)
    const csize = buf.readUInt32LE(cdOff + 20), usize = buf.readUInt32LE(cdOff + 24)
    const nameLen = buf.readUInt16LE(cdOff + 28), extraLen = buf.readUInt16LE(cdOff + 30), commentLen = buf.readUInt16LE(cdOff + 32), localOff = buf.readUInt32LE(cdOff + 42)
    const next = cdOff + 46 + nameLen + extraLen + commentLen
    if (csize === 0xffffffff || usize === 0xffffffff || localOff === 0xffffffff) fail('暂不支持 ZIP64 工作簿')
    if (next > eocd || localOff + 30 > cdStart || buf.readUInt16LE(cdOff + 34)) fail('工作簿压缩目录越界')
    if (flags & 0x41) fail('暂不支持加密工作簿，请先另存为未加密文件')
    if (![0, 8].includes(method)) fail('工作簿使用了暂不支持的压缩方式')
    expanded += usize
    if (usize > 64 * 1024 * 1024 || expanded > 160 * 1024 * 1024) fail('工作簿解压后过大，请拆分后再打开')
    const nameBytes = buf.subarray(cdOff + 46, cdOff + 46 + nameLen), name = nameBytes.toString('utf8')
    if (!name || name.includes('\\') || name.includes('\0') || name.startsWith('/') || /^[A-Za-z]:/.test(name) || name.split('/').some(p => p === '..' || p === '.') || names.has(name)) fail('工作簿中有重复或不安全的部件名称')
    names.add(name)
    if (buf.readUInt32LE(localOff) !== LOCAL || buf.readUInt16LE(localOff + 6) !== flags || buf.readUInt16LE(localOff + 8) !== method) fail('工作簿本地压缩头与目录不一致')
    const lNameLen = buf.readUInt16LE(localOff + 26), lExtraLen = buf.readUInt16LE(localOff + 28)
    const body = localOff + 30 + lNameLen + lExtraLen, end = body + csize
    if (end > cdStart || !buf.subarray(localOff + 30, localOff + 30 + lNameLen).equals(nameBytes) || (method === 0 && csize !== usize)) fail('工作簿压缩部件越界或大小不一致')
    if (!(flags & 8) && (buf.readUInt32LE(localOff + 14) !== crc || buf.readUInt32LE(localOff + 18) !== csize || buf.readUInt32LE(localOff + 22) !== usize)) fail('工作簿本地部件大小与目录不一致')
    spans.push([localOff, end])
    entries.push({ name, method, crc, flags: flags & 0x0800, usize, raw: buf.subarray(body, end), extra: buf.subarray(cdOff + 46 + nameLen, cdOff + 46 + nameLen + extraLen) })
    cdOff = next
  }
  if (cdOff !== eocd) fail('工作簿压缩目录长度不一致')
  spans.sort((a, b) => a[0] - b[0])
  for (let i = 1; i < spans.length; i++) if (spans[i][0] < spans[i - 1][1]) fail('工作簿压缩部件重复或重叠')
  return entries.map(entry => {
    let data
    try { data = entry.method === 0 ? entry.raw : inflateRawSync(entry.raw, { maxOutputLength: Math.max(entry.usize, 1) }) }
    catch { fail('工作簿压缩数据损坏或超过声明大小') }
    if (data.length !== entry.usize || crc32(data) !== entry.crc) fail('工作簿部件大小或校验值不匹配')
    return { ...entry, data }
  })
}

/**
 * Build a ZIP buffer. `[Content_Types].xml` goes first regardless of input order.
 * Unchanged members keep their original compressed bytes when `raw` is present and
 * `data` is not provided; anything else is deflate-compressed.
 * @param {{ name: string, data?: Buffer, raw?: Buffer, method?: number, crc?: number, usize?: number }[]} members
 * @returns {Buffer}
 */
export function writeZip(members) {
  const ordered = [...members].sort((a, b) =>
    (a.name === '[Content_Types].xml' ? -1 : 0) - (b.name === '[Content_Types].xml' ? -1 : 0))
  const local = [], central = []
  let offset = 0
  for (const member of ordered) {
    const nameBuf = Buffer.from(member.name, 'utf8')
    let raw, crc, usize, method
    if (member.raw !== undefined && member.data === undefined) {
      raw = member.raw; crc = member.crc; usize = member.usize; method = member.method
      if (method === 0 && usize === undefined) usize = raw.length
    } else {
      const plain = member.data ?? inflateRawSync(member.raw)
      method = member.method === 0 ? 0 : 8
      raw = method === 0 ? plain : deflateRawSync(plain, { level: 9 })
      crc = crc32(plain); usize = plain.length
    }
    const head = Buffer.alloc(30)
    head.writeUInt32LE(LOCAL, 0)
    head.writeUInt16LE(20, 4) // version needed
    head.writeUInt16LE(member.flags ?? 0x0800, 6)
    head.writeUInt16LE(method, 8)
    head.writeUInt16LE(0, 10); head.writeUInt16LE(0, 12) // time, date
    head.writeUInt32LE(crc >>> 0, 14)
    head.writeUInt32LE(raw.length, 18)
    head.writeUInt32LE(usize, 22)
    head.writeUInt16LE(nameBuf.length, 26)
    head.writeUInt16LE(0, 28)
    local.push(head, nameBuf, raw)
    const cent = Buffer.alloc(46)
    cent.writeUInt32LE(CDIR, 0)
    cent.writeUInt16LE(20, 4); cent.writeUInt16LE(20, 6)
    cent.writeUInt16LE(member.flags ?? 0x0800, 8)
    cent.writeUInt16LE(method, 10)
    cent.writeUInt16LE(0, 12); cent.writeUInt16LE(0, 14)
    cent.writeUInt32LE(crc >>> 0, 16)
    cent.writeUInt32LE(raw.length, 20)
    cent.writeUInt32LE(usize, 24)
    cent.writeUInt16LE(nameBuf.length, 28)
    cent.writeUInt32LE(0, 38) // external attrs
    cent.writeUInt32LE(offset, 42)
    central.push(cent, nameBuf)
    offset += 30 + nameBuf.length + raw.length
  }
  const cd = Buffer.concat(central)
  const end = Buffer.alloc(22)
  end.writeUInt32LE(EOCD, 0)
  end.writeUInt16LE(ordered.length, 8)
  end.writeUInt16LE(ordered.length, 10)
  end.writeUInt32LE(cd.length, 12)
  end.writeUInt32LE(offset, 16)
  return Buffer.concat([...local, cd, end])
}

const TABLE = (() => {
  const table = new Int32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1)
    table[n] = c
  }
  return table
})()

function crc32(buf) {
  let crc = ~0
  for (const byte of buf) crc = TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8)
  return ~crc >>> 0
}
