// 把技能目录挂到 ~/.agents/skills，让 Codex 和 DSH 都能发现。
//
// 为什么是 ~/.agents/skills：
//   - Codex 扫描 $HOME/.agents/skills（官方文档列出的 USER 范围）
//   - DSH  扫描 ~/.agents/skills（rank 500）
//   这是两者唯一共用、且跨项目生效的路径。
//
// 用目录联接（junction）而不是复制：仓库 pull 之后两边同时生效。
// junction 在 Windows 上创建不需要管理员权限。

import { mkdirSync, existsSync, lstatSync, readlinkSync, rmSync } from 'node:fs'
import { execFileSync } from 'node:child_process'
import { join, dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { homedir } from 'node:os'

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const SKILL_NAME = 'office-live-edit'
const SOURCE = join(ROOT, 'skills', SKILL_NAME)
const DEST_DIR = join(homedir(), '.agents', 'skills')
const DEST = join(DEST_DIR, SKILL_NAME)

const isWindows = process.platform === 'win32'
const dryRun = process.argv.includes('--dry-run')

function log(msg) { console.log(`  ${msg}`) }

console.log(`技能来源: ${SOURCE}`)
console.log(`目标位置: ${DEST}`)
console.log(`  （~/.agents/skills 是 Codex 与 DSH 共用的扫描路径）`)
console.log('')

if (!existsSync(SOURCE)) {
  console.error(`错误：找不到技能目录 ${SOURCE}`)
  process.exit(1)
}
if (!existsSync(join(SOURCE, 'SKILL.md'))) {
  console.error(`错误：${SOURCE} 下没有 SKILL.md`)
  process.exit(1)
}

if (dryRun) {
  log('dry-run：只检查，不做修改')
  console.log(`\n将要执行：`)
  if (isWindows) {
    console.log(`  mklink /J "${DEST}" "${SOURCE}"`)
  } else {
    console.log(`  ln -s "${SOURCE}" "${DEST}"`)
  }
  process.exit(0)
}

mkdirSync(DEST_DIR, { recursive: true })

// 已存在则先判断是不是我们自己建的链接
if (existsSync(DEST)) {
  let existing = null
  try {
    existing = lstatSync(DEST)
  } catch { /* ignore */ }

  const isLink = existing && (existing.isSymbolicLink() || (isWindows && lstatSync(DEST).isDirectory() && isJunction(DEST)))

  if (isLink) {
    const target = resolveTarget(DEST)
    if (target && resolve(target) === resolve(SOURCE)) {
      log('已存在指向同一位置的链接，无需操作')
      process.exit(0)
    }
    log(`已存在链接但指向别处: ${target}`)
    log('移除旧链接后重建')
    removeLink(DEST)
  } else {
    // 是真实目录，不擅自删除——可能用户自己放的副本
    const hasSkill = existsSync(join(DEST, 'SKILL.md'))
    console.error(`\n错误：${DEST} 已存在且不是链接${hasSkill ? '（看起来是一份真实副本）' : ''}。`)
    console.error('本脚本不会删除真实目录。请先手动处理：')
    console.error(`  - 想改用链接：先删除 ${DEST}`)
    console.error('  - 想保留副本：改用 cp -r 手动更新')
    process.exit(1)
  }
}

createLink(SOURCE, DEST)
log('链接已创建')

// 立刻验证
if (!existsSync(join(DEST, 'SKILL.md'))) {
  console.error('错误：链接创建后读不到 SKILL.md')
  process.exit(1)
}
log('验证通过：SKILL.md 可读')

console.log('')
console.log('完成。Codex 和 DSH 都会在下次扫描时发现这个技能。')
console.log('  Codex: 重启 Codex 后用 $office-live-edit 调用')
console.log('  DSH  : 直接生效，无需重启')
console.log('')
console.log('依赖提醒：运行插件的 Python 需要 pywin32')
console.log('  pip install --user pywin32')

// ---------------------------------------------------------------- 工具函数

function isJunction(p) {
  try {
    // junction 在 Node 里表现为目录，但 readlink 能读到目标
    return readlinkSync(p) !== null
  } catch {
    return false
  }
}

function resolveTarget(p) {
  try {
    return readlinkSync(p)
  } catch {
    return null
  }
}

function createLink(target, linkPath) {
  if (isWindows) {
    // mklink 是 cmd 内建命令，不能用 execFileSync 直接调
    execFileSync('cmd', ['/c', 'mklink', '/J', linkPath, target], { stdio: 'pipe' })
  } else {
    execFileSync('ln', ['-s', target, linkPath], { stdio: 'pipe' })
  }
}

function removeLink(p) {
  try {
    // junction / 符号链接用 rmdir 或 unlink 删除，不递归
    if (isWindows) {
      execFileSync('cmd', ['/c', 'rmdir', p], { stdio: 'pipe' })
    } else {
      rmSync(p, { force: true })
    }
  } catch (e) {
    rmSync(p, { force: true, recursive: false })
  }
}
