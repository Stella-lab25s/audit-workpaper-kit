/**
 * 审计底稿助手 / Audit workpaper assistant.
 *
 * Three Host tools that wrap `engine/workpaper.py`:
 *   - workpaper_demo     生成合成账簿与空白底稿模板（无客户数据）
 *   - workpaper_sample   按规则抽样并回填底稿，每行带抽样理由
 *   - workpaper_validate 跑校验规则，输出带规则号与 Excel 行号的异常清单
 *
 * 设计：工具只做参数整理与进程调用，全部业务规则留在 engine/ 与 rules.json，
 * 这样命令行、插件、CI 三条路跑的是同一份逻辑。
 */
import { execFile } from 'node:child_process'
import { homedir } from 'node:os'
import { dirname, isAbsolute, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'

const execFileAsync = promisify(execFile)
const packageDir = dirname(fileURLToPath(import.meta.url))
const enginePath = join(packageDir, 'engine', 'workpaper.py')

export const name = 'audit-workpaper-kit'
export const inject = ['tools']

const SUMMARY_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  required: ['ok', 'summary'],
  properties: {
    ok: { type: 'boolean' },
    rows: { type: 'number' },
    sampled: { type: 'number' },
    exceptions: { type: 'number' },
    files: { type: 'array', items: { type: 'string' } },
    summary: { type: 'string' },
  },
}

/**
 * Pick an interpreter that can import openpyxl: explicit config, then
 * DSH_WORKPAPER_PYTHON, then PATH `python3`/`python`, then the DSH bundled
 * runtime. The first candidate that imports the dependency wins and sticks.
 */
let cachedPython

async function resolvePython(config) {
  if (cachedPython !== undefined) return cachedPython
  const candidates = []
  if (typeof config.python === 'string' && config.python) candidates.push(config.python)
  if (process.env.DSH_WORKPAPER_PYTHON) candidates.push(process.env.DSH_WORKPAPER_PYTHON)
  candidates.push('python3', 'python')
  // Desktop ships a bundled runtime with openpyxl; the shell-level DSH_HOME is
  // not visible to the Host process, so probe the default profile layout too.
  if (process.env.DSH_HOME) {
    candidates.push(join(process.env.DSH_HOME, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'python', 'bin', 'python3'))
  }
  candidates.push(join(homedir(), '.dsh', 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'python', 'bin', 'python3'))
  for (const candidate of candidates) {
    try {
      await execFileAsync(candidate, ['-c', 'import openpyxl'], { timeout: 15000 })
      cachedPython = candidate
      return candidate
    } catch {
      // try the next interpreter
    }
  }
  throw new Error(
    `找不到可用的 Python 解释器：${candidates.join(', ')} 都无法导入 openpyxl。`
    + '请安装依赖（pip install openpyxl），或在插件配置里设置 python 指向一个已安装 openpyxl 的解释器。',
  )
}

/** Run the engine and turn its JSON stdout into one model-readable summary. */
async function runEngine(ctx, config, args, exec) {
  const python = await resolvePython(config)
  const cwd = await sessionCwd(ctx, exec)
  const absolute = (value) => (value === undefined || isAbsolute(value) ? value : resolve(cwd ?? process.cwd(), value))

  const argv = [enginePath, args.command]
  if (args.ledger !== undefined) argv.push('--ledger', absolute(args.ledger))
  if (args.template !== undefined) argv.push('--template', absolute(args.template))
  if (args.rules !== undefined) argv.push('--rules', absolute(args.rules))
  if (args.out !== undefined) argv.push('--out', absolute(args.out))
  else argv.push('--out', absolute(join('out', args.command)))

  let stdout
  try {
    const result = await execFileAsync(python, argv, {
      cwd: cwd ?? process.cwd(),
      maxBuffer: 8 * 1024 * 1024,
      signal: exec.signal,
    })
    stdout = result.stdout
  } catch (error) {
    const detail = typeof error?.stderr === 'string' && error.stderr.trim() ? error.stderr.trim().split('\n').slice(-6).join('\n') : String(error)
    throw new Error(`workpaper engine failed (${python} ${enginePath}): ${detail}`)
  }

  // 引擎只在 stdout 输出一个 JSON 对象（可能是缩进多行），从第一个 { 起整体解析。
  const text = stdout.trim()
  const start = text.indexOf('{')
  if (start < 0) throw new Error(`workpaper engine returned no JSON: ${text.slice(0, 200)}`)
  const payload = JSON.parse(text.slice(start))
  const generated = (payload.files ?? []).map((name) => (payload.out ? join(String(payload.out), String(name)) : name))
  const files = [payload.filled, payload.exceptions_file, ...generated].filter(Boolean)
  // 只回传 schema 声明的字段，避免 additionalProperties 校验失败。
  const result = { ok: payload.ok !== false, files, summary: renderSummary(payload, files) }
  for (const key of ['rows', 'sampled', 'exceptions']) {
    if (payload[key] !== undefined) result[key] = payload[key]
  }
  return result
}

async function sessionCwd(ctx, exec) {
  const service = ctx.get('workingDirectory')
  if (service === undefined || exec.agent === undefined) return undefined
  try {
    return await service.ensure(exec.agent, exec.signal)
  } catch {
    return undefined
  }
}

function renderSummary(payload, files) {
  const lines = []
  if (payload.rows !== undefined) lines.push(`账簿分录: ${payload.rows} 行`)
  if (payload.sampled !== undefined) lines.push(`抽样: ${payload.sampled} 张凭证（每行带抽样理由）`)
  if (payload.exceptions !== undefined) {
    const levels = Object.entries(payload.by_level ?? {}).map(([level, count]) => `${level}${count}`).join(' / ')
    lines.push(`异常: ${payload.exceptions} 条${levels ? `（${levels}）` : ''}`)
  }
  for (const file of files) lines.push(`输出: ${file}`)
  return lines.join('\n')
}

/** Shared output projection: one text block per call. */
function textOutput(title) {
  return {
    schema: SUMMARY_SCHEMA,
    render: (_args, value) => [{ type: 'text', text: `${title}\n${value.summary}` }],
  }
}

export function apply(ctx, config = {}) {
  const ledger = {
    type: 'string',
    required: true,
    description: '序时账 Excel 路径（.xlsx）。相对路径按会话工作目录解析。只读，不会被修改。',
  }
  const template = {
    type: 'string',
    required: true,
    description: '底稿模板 Excel 路径。抽样结果写入其中的「抽样」工作表。',
  }
  const rules = {
    type: 'string',
    description: '规则 JSON 路径（列映射、期间、抽样大小、启用的校验）。省略时使用内置默认值。',
  }
  const out = {
    type: 'string',
    description: '输出目录。省略时写到 out/<命令名>/。目录不存在会自动创建。',
  }

  ctx.tools.register({
    name: 'workpaper_demo',
    description: '生成一套合成序时账与空白底稿模板，用于演示或首次试跑。不含任何客户数据。',
    parameters: { out: { type: 'string', description: '输出目录，省略时写到 demo/。' } },
    output: textOutput('已生成演示数据'),
    async execute(args, exec) {
      return runEngine(ctx, config, { command: 'demo', out: args.out ?? 'demo' }, exec)
    },
  })

  ctx.tools.register({
    name: 'workpaper_sample',
    description: '从序时账中按金额、关键科目、职责分离、调整性关键词、期末时点打分抽样，并把样本与抽样理由回填进底稿模板。',
    parameters: { ledger, template, rules, out },
    output: textOutput('抽样完成'),
    async execute(args, exec) {
      return runEngine(ctx, config, { command: 'sample', ...args }, exec)
    },
  })

  ctx.tools.register({
    name: 'workpaper_validate',
    description: '对序时账跑 8 条校验规则（借贷平衡、必填、职责分离、期间外、凭证号多日期、分录重复、金额离群、抽样覆盖率），输出带规则号与 Excel 行号的异常清单（.xlsx）。',
    parameters: { ledger, rules, out },
    output: textOutput('校验完成'),
    async execute(args, exec) {
      return runEngine(ctx, config, { command: 'validate', ...args }, exec)
    },
  })
}
