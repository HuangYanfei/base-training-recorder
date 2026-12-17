/**
 * 培训记录生成器 · 核心逻辑
 * 签到/成绩表解析 → 匹配员工信息表 → 写入培训记录事实表
 * 依据：插件需求v1-培训记录生成器.md（2026-12-17 与 cc 确认）
 */
import * as XLSX from 'xlsx'
import { bitable } from '@lark-base-open/js-sdk'

/* ---------------- 表定位（按名字，稳定映射） ---------------- */

const T_EMP = '员工信息表'
const T_TRAINING = '培训表'
const T_RECORD = '培训记录'

export interface Conn {
  empTable: any
  trainingTable: any
  recordTable: any
  empFields: any[]
  recFields: any[]
}

export async function connect(): Promise<Conn> {
  const base = bitable.base
  const empTable = await base.getTableByName(T_EMP)
  const trainingTable = await base.getTableByName(T_TRAINING)
  const recordTable = await base.getTableByName(T_RECORD)
  const empFields = await empTable.getFieldMetaList()
  const recFields = await recordTable.getFieldMetaList()
  return { empTable, trainingTable, recordTable, empFields, recFields }
}

/* ---------------- 人员 ---------------- */

export interface Employee {
  recordId: string
  name: string
  ldap: string
  empId: string
  dept: string
}

const norm = (s: unknown) => String(s ?? '').trim()

export async function loadEmployees(table: any): Promise<Employee[]> {
  const out: Employee[] = []
  let pageToken: string | undefined
  for (let page = 0; page < 40; page += 1) {
    const res = await table.getRecords({ pageSize: 500, pageToken })
    for (const rec of res.getRecords() ?? res.records ?? []) {
      const f = rec.fields as Record<string, unknown>
      const name = norm(f['姓名'])
      if (!name) continue
      out.push({
        recordId: rec.recordId,
        name,
        ldap: norm(f['LDAP账号']),
        empId: norm(f['员工ID']),
        dept: Array.isArray(f['一级部门']) ? norm((f['一级部门'][0] as any)?.text) : norm(f['一级部门']),
      })
    }
    const pt = res.pageToken
    if (!res.hasMore || !pt) break
    pageToken = pt
  }
  return out
}

/* ---------------- 培训 ---------------- */

export interface Training {
  recordId: string
  title: string
  passScore: number | null
  status: string
}

export async function loadTrainings(table: any): Promise<Training[]> {
  const out: Training[] = []
  let pageToken: string | undefined
  for (let page = 0; page < 20; page += 1) {
    const res = await table.getRecords({ pageSize: 500, pageToken })
    for (const rec of res.getRecords() ?? res.records ?? []) {
      const f = rec.fields as Record<string, unknown>
      const title = norm(f['培训主题'])
      if (!title) continue
      const pass = f['考核通过标准']
      out.push({
        recordId: rec.recordId,
        title,
        passScore: typeof pass === 'number' ? pass : null,
        status: norm(f['状态']),
      })
    }
    const pt = res.pageToken
    if (!res.hasMore || !pt) break
    pageToken = pt
  }
  return out
}

/** 幂等：读「某次培训」已存在的员工 recordId 集合 */
export async function loadExistingForTraining(
  recordTable: any,
  trainingRecordId: string,
  empLinkFieldId: string,
  trainLinkFieldId: string,
): Promise<Set<string>> {
  const exist = new Set<string>()
  let pageToken: string | undefined
  for (let page = 0; page < 40; page += 1) {
    const res = await recordTable.getRecords({ pageSize: 500, pageToken })
    for (const rec of res.getRecords() ?? res.records ?? []) {
      const f = rec.fields as Record<string, unknown>
      const trainLink = f[trainLinkFieldId] as any[] | undefined
      const empLink = f[empLinkFieldId] as any[] | undefined
      const inTraining = Array.isArray(trainLink) && trainLink.some((x) => String(x && x.recordId ? x.recordId : x) === trainingRecordId)
      if (!inTraining) continue
      if (Array.isArray(empLink)) {
        for (const x of empLink) {
          const rid = String(x && x.recordId ? x.recordId : x)
          if (rid) exist.add(rid)
        }
      }
    }
    const pt = res.pageToken
    if (!res.hasMore || !pt) break
    pageToken = pt
  }
  return exist
}

/* ---------------- 签到表解析 ---------------- */

export interface RosterRow {
  name: string
  score: string
  status: string
}

const STATUS_WORDS = ['已参加', '参加', '缺席', '请假', '缺勤']

export function parseRoster(buffer: ArrayBuffer): { rows: RosterRow[]; problems: string[] } {
  const wb = XLSX.read(buffer, { type: 'array', cellDates: true })
  const problems: string[] = []
  const rows: RosterRow[] = []
  for (const name of wb.SheetNames) {
    const grid = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[name], { header: 1, defval: '', raw: false })
    let head = -1
    let nameCol = -1
    let scoreCol = -1
    let statusCol = -1
    for (let i = 0; i < Math.min(grid.length, 20); i += 1) {
      const cells = grid[i].map((c) => norm(c))
      const ni = cells.findIndex((c) => /姓名|名字|name/i.test(c))
      if (ni < 0) continue
      head = i
      nameCol = ni
      scoreCol = cells.findIndex((c) => /成绩|分数|考核|得分|result|score/i.test(c))
      statusCol = cells.findIndex((c) => /状态|参与|出勤|attendance/i.test(c))
      break
    }
    if (head < 0) {
      problems.push('sheet「' + name + '」没找到姓名列，跳过')
      continue
    }
    for (let r = head + 1; r < grid.length; r += 1) {
      const row = grid[r] ?? []
      const pname = norm(row[nameCol])
      if (!pname || /合计|总计|小计|制表/.test(pname)) continue
      const score = scoreCol >= 0 ? norm(row[scoreCol]) : ''
      let status = statusCol >= 0 ? norm(row[statusCol]) : ''
      if (!status) {
        const hit = STATUS_WORDS.find((w) => (score + pname).includes(w))
        status = hit || '已参加'
      } else {
        status = STATUS_WORDS.find((w) => status.includes(w)) || '已参加'
      }
      rows.push({ name: pname, score, status })
    }
  }
  if (!rows.length) problems.push('整个文件没有解析到任何名单行')
  return { rows, problems }
}

/* ---------------- 匹配 ---------------- */

export interface MatchResult {
  matched: { row: RosterRow; emp: Employee }[]
  unmatched: RosterRow[]
  duplicateNames: string[]
}

export function matchEmployees(rows: RosterRow[], employees: Employee[]): MatchResult {
  const byName = new Map<string, Employee[]>()
  for (const e of employees) {
    const arr = byName.get(e.name) ?? []
    arr.push(e)
    byName.set(e.name, arr)
  }
  const matched: MatchResult['matched'] = []
  const unmatched: RosterRow[] = []
  const dup = new Set<string>()
  for (const row of rows) {
    const cands = byName.get(row.name)
    if (!cands || !cands.length) {
      unmatched.push(row)
    } else {
      if (cands.length > 1) dup.add(row.name)
      matched.push({ row, emp: cands[0] })
    }
  }
  return { matched, unmatched, duplicateNames: Array.from(dup) }
}

/* ---------------- 写入（幂等） ---------------- */

export interface WriteSummary {
  created: number
  skipped: number
}

export async function writeRecords(
  conn: Conn,
  trainingRecordId: string,
  passScore: number | null,
  matched: MatchResult['matched'],
  onProgress?: (done: number, total: number) => void,
): Promise<WriteSummary> {
  const { recordTable, recFields } = conn
  const empLinkField = recFields.find((f: any) => f.name === '人员')
  const trainLinkField = recFields.find((f: any) => f.name === '培训')
  const statusField = recFields.find((f: any) => f.name === '参与状态')
  const scoreField = recFields.find((f: any) => f.name === '考核成绩')
  const passField = recFields.find((f: any) => f.name === '是否通过')
  const titleField = recFields.find((f: any) => f.name === '记录标题')
  if (!empLinkField || !trainLinkField) throw new Error('培训记录表缺少 人员/培训 关联字段')

  const statusOptions = (statusField && statusField.options ? statusField.options : []) as { name: string }[]
  const passOptions = (passField && passField.options ? passField.options : []) as { name: string }[]
  const optByName = (opts: { name: string }[], v: string) => {
    const hit = opts.find((o) => o.name === v)
    return hit ? hit.name : v
  }

  const existing = await loadExistingForTraining(recordTable, trainingRecordId, empLinkField.id, trainLinkField.id)

  const trainingTitle = await conn.trainingTable.getRecordById(trainingRecordId).then((r: any) => {
    const f = r.fields as Record<string, unknown>
    return norm(f['培训主题'])
  })

  const payload = matched
    .filter(({ emp }) => !existing.has(emp.recordId))
    .map(({ row, emp }) => {
      const fields: Record<string, unknown> = {}
      if (titleField) fields[titleField.id] = row.name + '·' + trainingTitle
      fields[empLinkField.id] = [emp.recordId]
      fields[trainLinkField.id] = [trainingRecordId]
      if (statusField) fields[statusField.id] = optByName(statusOptions, row.status)
      if (scoreField) fields[scoreField.id] = row.score || ''
      if (passField) fields[passField.id] = optByName(passOptions, derivePass(row.score, passScore, passOptions))
      return { fields }
    })

  const skipped = matched.length - payload.length
  const CHUNK = 100
  let done = 0
  for (let i = 0; i < payload.length; i += CHUNK) {
    const slice = payload.slice(i, i + CHUNK)
    await recordTable.addRecords(slice as any)
    done += slice.length
    if (onProgress) onProgress(done, payload.length)
  }
  return { created: payload.length, skipped }
}

/** 通过判定：数字成绩比对考核通过标准；文本直接映射；否则待评定 */
function derivePass(score: string, passScore: number | null, passOptions: { name: string }[]): string {
  const s = score.trim()
  const has = (v: string) => passOptions.some((o) => o.name === v)
  if (/通过|合格/.test(s) && !/不通过|不合格/.test(s)) return has('通过') ? '通过' : s
  if (/不通过|不合格/.test(s)) return has('不通过') ? '不通过' : s
  const num = parseFloat(s)
  if (Number.isFinite(num) && passScore !== null) {
    const ok = num >= passScore
    const v = ok ? '通过' : '不通过'
    return has(v) ? v : s
  }
  return has('待评定') ? '待评定' : s
}
