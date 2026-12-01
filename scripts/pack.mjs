// 打包插件为可分发的 zip。零依赖，只用 Node 内置模块。
import { readdirSync, statSync, mkdirSync, createWriteStream, readFileSync } from 'node:fs'
import { join, relative, posix } from 'node:path'
import { fileURLToPath } from 'node:url'
import { dirname } from 'node:path'
import { createDeflateRaw } from 'node:zlib'

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..')
const OUT = join(ROOT, 'dist')

// 不打包的东西
const EXCLUDE_DIRS = new Set(['node_modules', '.git', 'dist', '__pycache__'])
const EXCLUDE_FILES = new Set(['.DS_Store', 'Thumbs.db'])
const EXCLUDE_EXT = new Set(['.pyc'])

function walk(dir, base, out = []) {
  for (const name of readdirSync(dir)) {
    const full = join(dir, name)
    const st = statSync(full)
    if (st.isDirectory()) {
      if (EXCLUDE_DIRS.has(name)) continue
      walk(full, base, out)
    } else {
      if (EXCLUDE_FILES.has(name)) continue
      if (EXCLUDE_EXT.has(name.slice(name.lastIndexOf('.')))) continue
      out.push({ full, rel: relative(base, full).split('\\').join('/') })
    }
  }
  return out
}

// ---- 最小 zip 写入器 ----
function crc32(buf) {
  let c
  const table = crc32.table || (crc32.table = (() => {
    const t = new Int32Array(256)
    for (let n = 0; n < 256; n++) {
      c = n
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
      t[n] = c
    }
    return t
  })())
  let crc = -1
  for (let i = 0; i < buf.length; i++) crc = (crc >>> 8) ^ table[(crc ^ buf[i]) & 0xff]
  return (crc ^ -1) >>> 0
}

function dosTime(d) {
  const time = ((d.getHours() & 31) << 11) | ((d.getMinutes() & 63) << 5) | (d.getSeconds() >> 1 & 31)
  const date = (((d.getFullYear() - 1980) & 127) << 9) | ((d.getMonth() + 1 & 15) << 5) | (d.getDate() & 31)
  return { time, date }
}

function buildZip(entries) {
  const chunks = []
  const central = []
  let offset = 0
  const now = new Date()

  for (const e of entries) {
    const nameBuf = Buffer.from(e.rel, 'utf8')
    const data = readFileSync(e.full)
    const crc = crc32(data)
    const { time, date } = dosTime(now)

    const local = Buffer.alloc(30)
    local.writeUInt32LE(0x04034b50, 0)
    local.writeUInt16LE(20, 4)
    local.writeUInt16LE(0x0800, 6)   // UTF-8 标志
    local.writeUInt16LE(8, 8)        // deflate
    local.writeUInt16LE(time, 10)
    local.writeUInt16LE(date, 12)
    local.writeUInt32LE(crc, 14)
    local.writeUInt32LE(data.length, 18)
    local.writeUInt32LE(data.length, 22)
    local.writeUInt16LE(nameBuf.length, 26)
    local.writeUInt16LE(0, 28)

    chunks.push(local, nameBuf)
    offset += local.length + nameBuf.length

    const c = Buffer.alloc(46)
    c.writeUInt32LE(0x02014b50, 0)
    c.writeUInt16LE(20, 4)
    c.writeUInt16LE(20, 6)
    c.writeUInt16LE(0x0800, 8)
    c.writeUInt16LE(8, 10)
    c.writeUInt16LE(time, 12)
    c.writeUInt16LE(date, 14)
    c.writeUInt32LE(crc, 16)
    c.writeUInt32LE(data.length, 20)
    c.writeUInt32LE(data.length, 24)
    c.writeUInt16LE(nameBuf.length, 28)
    c.writeUInt16LE(0, 30)
    c.writeUInt16LE(0, 32)
    c.writeUInt16LE(0, 34)
    c.writeUInt16LE(0, 36)
    c.writeUInt32LE(0, 38)
    c.writeUInt32LE(offset, 42)
    central.push(c, nameBuf)

    // store（不压缩）——体积小，省掉 deflate 实现的复杂度
    chunks.push(data)
    offset += data.length
  }

  const centralBuf = Buffer.concat(central)
  const end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50, 0)
  end.writeUInt16LE(0, 4)
  end.writeUInt16LE(0, 6)
  end.writeUInt16LE(entries.length, 8)
  end.writeUInt16LE(entries.length, 10)
  end.writeUInt32LE(centralBuf.length, 12)
  end.writeUInt32LE(offset, 16)
  end.writeUInt16LE(0, 20)

  return Buffer.concat([...chunks, centralBuf, end])
}

// ---- 主流程 ----
const manifest = JSON.parse(readFileSync(join(ROOT, '.codex-plugin', 'plugin.json'), 'utf8'))
const entries = walk(ROOT, ROOT)
mkdirSync(OUT, { recursive: true })
const zipPath = join(OUT, `${manifest.name}-${manifest.version}.zip`)
const buf = buildZip(entries)
const { writeFileSync } = await import('node:fs')
writeFileSync(zipPath, buf)

console.log(`打包完成: ${zipPath}`)
console.log(`  文件数: ${entries.length}`)
console.log(`  大小: ${(buf.length / 1024).toFixed(1)} KB`)
for (const e of entries) console.log(`    ${e.rel}`)
