// 插件结构与清单校验。零依赖。
import { readdirSync, readFileSync, statSync, existsSync } from 'node:fs'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..')
let failed = 0

function ok(msg) { console.log(`  ok    ${msg}`) }
function bad(msg) { console.error(`  FAIL  ${msg}`); failed++ }
function warn(msg) { console.log(`  warn  ${msg}`) }

console.log('检查插件结构与清单\n')

// 1. 必需文件
console.log('必需文件:')
for (const f of ['.codex-plugin/plugin.json', '.agents/plugins/marketplace.json', 'package.json', 'README.md', 'LICENSE']) {
  const p = join(ROOT, f)
  existsSync(p) ? ok(f) : bad(`缺少 ${f}`)
}

// 2. 清单可解析且字段齐全
console.log('\n清单字段:')
let manifest = null
try {
  manifest = JSON.parse(readFileSync(join(ROOT, '.codex-plugin', 'plugin.json'), 'utf8'))
  for (const k of ['name', 'version', 'description']) {
    manifest[k] ? ok(`plugin.json.${k} = ${manifest[k]}`) : bad(`plugin.json 缺少 ${k}`)
  }
  if (manifest.name && !/^[a-z0-9]+(-[a-z0-9]+)*$/.test(manifest.name)) {
    bad(`plugin.json.name 必须是 kebab-case，实际为 ${manifest.name}`)
  }
  if (manifest.skills && !manifest.skills.startsWith('./')) {
    bad(`plugin.json.skills 必须以 ./ 开头，实际为 ${manifest.skills}`)
  }
  manifest.skills ? ok(`plugin.json.skills = ${manifest.skills}`) : bad('plugin.json 缺少 skills')
} catch (e) {
  bad(`plugin.json 解析失败: ${e.message}`)
}

// 3. marketplace 与 manifest 一致
console.log('\nmarketplace 一致性:')
try {
  const cat = JSON.parse(readFileSync(join(ROOT, '.agents/plugins/marketplace.json'), 'utf8'))
  cat.name ? ok(`catalog.name = ${cat.name}`) : bad('marketplace.json 缺少 name')
  const hit = (cat.plugins || []).find(p => p.name === manifest?.name)
  hit ? ok(`catalog 含插件 ${hit.name}`) : bad(`catalog 未列出 ${manifest?.name}`)
  if (hit) {
    hit.source?.path === './' ? ok('source.path = ./') : bad(`source.path 应为 ./，实际 ${hit.source?.path}`)
  }
} catch (e) {
  bad(`marketplace.json 解析失败: ${e.message}`)
}

// 4. skill 目录与 SKILL.md
console.log('\n技能:')
const skillRoot = join(ROOT, manifest?.skills?.replace('./', '') || 'skills')
if (!existsSync(skillRoot)) {
  bad(`技能目录不存在: ${skillRoot}`)
} else {
  const dirs = readdirSync(skillRoot).filter(n => statSync(join(skillRoot, n)).isDirectory())
  if (!dirs.length) bad('技能目录下没有任何技能')
  for (const d of dirs) {
    const sm = join(skillRoot, d, 'SKILL.md')
    if (!existsSync(sm)) { bad(`${d}/ 缺少 SKILL.md`); continue }
    const raw = readFileSync(sm, 'utf8')
    const m = raw.match(/^---\r?\n([\s\S]*?)\r?\n---/)
    if (!m) { bad(`${d}/SKILL.md 缺少 YAML frontmatter`); continue }
    const fm = m[1]
    const name = fm.match(/^name:\s*(.+)$/m)?.[1]?.trim()
    const desc = fm.match(/^description:\s*(.+)$/m)?.[1]?.trim()
    name ? ok(`${d}: name = ${name}`) : bad(`${d}: 缺少 name`)
    desc ? ok(`${d}: description ${desc.length} 字符`) : bad(`${d}: 缺少 description`)
    if (name && name !== d) warn(`${d}: 目录名与 name 不一致（${name}）`)

    // 引用文件是否真实存在
    const refs = [...raw.matchAll(/\((references\/[^)]+|scripts\/[^)]+)\)/g)].map(x => x[1])
    for (const r of new Set(refs)) {
      existsSync(join(skillRoot, d, r)) ? ok(`${d}: 引用 ${r} 存在`) : bad(`${d}: 引用的 ${r} 不存在`)
    }
  }
}

// 5. 脚本语法
console.log('\n脚本:')
const officePy = join(skillRoot, 'office-live-edit', 'scripts', 'office.py')
existsSync(officePy) ? ok('office.py 存在') : warn('未找到 office.py')

console.log('')
if (failed) {
  console.error(`校验未通过：${failed} 项失败`)
  process.exit(1)
} else {
  console.log('校验通过。')
}
