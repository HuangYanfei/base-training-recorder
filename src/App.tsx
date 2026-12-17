import { useEffect, useRef, useState, type CSSProperties } from 'react'
import {
  connect,
  loadEmployees,
  loadTrainings,
  loadExistingForTraining,
  matchEmployees,
  parseRoster,
  writeRecords,
  type Conn,
  type Employee,
  type MatchResult,
  type RosterRow,
  type Training,
} from './training'

const C = {
  text: '#1F2329', sub: '#646A73', line: '#E5E6EB', primary: '#3370FF',
  warn: '#B35C00', warnBg: '#FFF7E8', ok: '#00875A', err: '#D83931', bg: '#fff',
}

export default function App() {
  const [phase, setPhase] = useState<'connecting' | 'ready' | 'error'>('connecting')
  const [errMsg, setErrMsg] = useState('')
  const connRef = useRef<Conn | null>(null)

  const [employees, setEmployees] = useState<Employee[]>([])
  const [trainings, setTrainings] = useState<Training[]>([])
  const [trainingId, setTrainingId] = useState('')
  const [rows, setRows] = useState<RosterRow[]>([])
  const [problems, setProblems] = useState<string[]>([])
  const [match, setMatch] = useState<MatchResult | null>(null)
  const [busy, setBusy] = useState('')
  const [message, setMessage] = useState('')
  const [pasteText, setPasteText] = useState('')
  const fileRef = useRef<HTMLInputElement>(null)

  useEffect(() => {
    let alive = true
    void (async () => {
      try {
        const conn = await connect()
        if (!alive) return
        connRef.current = conn
        const emps = await loadEmployees(conn.empTable)
        const trs = await loadTrainings(conn.trainingTable)
        if (!alive) return
        setEmployees(emps)
        setTrainings(trs)
        if (trs.length) setTrainingId(trs[0].recordId)
        setPhase('ready')
      } catch (err) {
        if (!alive) return
        setErrMsg('连不上多维表格：' + String(err))
        setPhase('error')
      }
    })()
    return () => { alive = false }
  }, [])

  const doMatch = (parsed: RosterRow[], problems: string[]) => {
    setRows(parsed)
    setProblems(problems)
    const m = matchEmployees(parsed, employees)
    setMatch(m)
    setMessage('解析 ' + parsed.length + ' 行：匹配 ' + m.matched.length + '，未匹配 ' + m.unmatched.length)
  }

  const pickFile = async (file: File | undefined) => {
    if (!file) return
    setBusy('解析中')
    try { doMatch(...(Object.values(parseRoster(await file.arrayBuffer())) as [RosterRow[], string[]])) }
    catch (err) { setMessage('解析失败：' + String(err)) }
    finally { setBusy('') }
  }

  const doParsePaste = () => {
    if (!pasteText.trim()) return
    setBusy('解析中')
    try {
      const grid = pasteText.split(/\r?\n/).map((l) => l.split(/\t|,|，/).map((c) => c.trim()))
      const rows = grid
        .filter((cells) => cells.some((c) => c))
        .filter((cells) => !/合计|总计|姓名|名字/.test(cells.join('')))
        .map((cells) => {
          const name = cells.find((c) => c && !/^[0-9.通过不合格分\s]+$/i.test(c)) ?? ''
          const score = cells.filter((c) => c !== name).find((c) => c) ?? ''
          return { name, score, status: '已参加' }
        })
        .filter((r) => r.name)
      doMatch(rows, [])
    } finally { setBusy('') }
  }

  const write = async () => {
    const conn = connRef.current
    if (!conn || !trainingId || !match) return
    setBusy('写入中')
    setMessage('')
    try {
      const res = await writeRecords(conn, trainingId, null, match.matched, (d, t) => setMessage('写入中 ' + d + '/' + t))
      setMessage('完成：新建 ' + res.created + ' 条，跳过已有 ' + res.skipped + ' 条')
      setRows([]); setMatch(null); setPasteText('')
    } catch (err) {
      setMessage('写入失败：' + String(err))
    } finally { setBusy('') }
  }

  if (phase === 'connecting') return <div style={{ padding: 12, color: C.sub }}>连接多维表格中…</div>
  if (phase === 'error') return (
    <div style={{ padding: 12 }}>
      <div style={{ color: C.err, marginBottom: 8 }}>{errMsg}</div>
      <button style={btn} onClick={() => window.location.reload()}>重试</button>
    </div>
  )

  return (
    <div style={{ background: C.bg, color: C.text, fontSize: 12, padding: 10, minHeight: '100%', boxSizing: 'border-box' }}>
      <div style={{ display: 'flex', alignItems: 'center', gap: 6, marginBottom: 8 }}>
        <span style={{ width: 6, height: 6, borderRadius: 3, background: C.ok }} />
        <b>培训记录生成器</b>
        <span style={{ flex: 1 }} />
        <span style={{ color: C.sub }}>员工 {employees.length} 人 · 培训 {trainings.length} 场</span>
      </div>

      <div style={{ marginBottom: 8 }}>
        <div style={{ color: C.sub, marginBottom: 4 }}>① 选择培训（培训表）</div>
        <select value={trainingId} onChange={(e) => setTrainingId(e.target.value)} style={{ ...input, width: '100%' }}>
          {trainings.map((t) => (
            <option key={t.recordId} value={t.recordId}>
              {t.title}{t.passScore !== null ? '（及格 ' + t.passScore + ' 分）' : ''}{t.status ? ' [' + t.status + ']' : ''}
            </option>
          ))}
        </select>
      </div>

      <div style={{ marginBottom: 8 }}>
        <div style={{ color: C.sub, marginBottom: 4 }}>② 签到表 / 成绩表</div>
        <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" style={{ display: 'none' }}
          onChange={(e) => void pickFile(e.target.files?.[0])} />
        <div onClick={() => fileRef.current?.click()}
          onDragOver={(e) => e.preventDefault()}
          onDrop={(e) => { e.preventDefault(); void pickFile(e.dataTransfer.files?.[0]) }}
          style={{ border: '1px dashed ' + C.line, borderRadius: 4, padding: '14px 8px', textAlign: 'center', color: C.sub, cursor: 'pointer', marginBottom: 6 }}>
          {busy === '解析中' ? '解析中…' : '拖入 Excel/CSV，或点此选择'}
        </div>
        <textarea value={pasteText} onChange={(e) => setPasteText(e.target.value)}
          placeholder="也可以直接粘贴：每行一条「姓名（Tab/逗号）成绩」"
          style={{ ...input, width: '100%', height: 54, resize: 'vertical' }} />
        <button style={{ ...btn, marginTop: 4 }} onClick={doParsePaste} disabled={!pasteText.trim() || !!busy}>
          解析粘贴内容
        </button>
      </div>

      {!!problems.length && (
        <div style={{ background: C.warnBg, color: C.warn, padding: 8, borderRadius: 4, marginBottom: 8 }}>
          {problems.slice(0, 5).map((p, i) => <div key={i}>{p}</div>)}
        </div>
      )}

      {match && (
        <div style={{ border: '1px solid ' + C.line, borderRadius: 4, padding: 8, marginBottom: 8 }}>
          <div style={{ marginBottom: 4 }}>③ 预览：匹配 {match.matched.length} 人 / 未匹配 {match.unmatched.length} 人</div>
          {match.matched.slice(0, 5).map(({ row, emp }, i) => (
            <div key={i} style={{ padding: '2px 0', borderTop: i ? '1px solid ' + C.line : undefined }}>
              ✓ {row.name}（{emp.dept || '部门未知'}）— {row.score || '无成绩'}
            </div>
          ))}
          {match.matched.length > 5 && <div style={{ color: C.sub }}>…共 {match.matched.length} 人</div>}
          {!!match.unmatched.length && (
            <div style={{ color: C.err, marginTop: 4 }}>
              ⚠ 未匹配到员工档案：{match.unmatched.map((r) => r.name).join('、')}（这些人不会写入，请先在员工信息表建档）
            </div>
          )}
          {!!match.duplicateNames.length && (
            <div style={{ color: C.warn, marginTop: 4 }}>
              ⚠ 重名：{match.duplicateNames.join('、')}（默认取第一人，如有误请人工核对）
            </div>
          )}
        </div>
      )}

      <button onClick={() => void write()} disabled={!match || !!busy || !trainingId}
        style={{ ...bigBtn, background: !match || !!busy ? '#DEE0E3' : C.primary, color: !match || !!busy ? C.sub : '#fff' }}>
        {busy || '③ 生成培训记录'}
      </button>
      {!!message && <div style={{ marginTop: 8, color: C.sub }}>{message}</div>}
    </div>
  )
}

const input: CSSProperties = { border: '1px solid ' + C.line, borderRadius: 4, padding: '5px 8px', fontSize: 12, color: C.text }
const btn: CSSProperties = { border: '1px solid ' + C.line, borderRadius: 4, background: '#fff', padding: '3px 10px', fontSize: 12, cursor: 'pointer', color: C.text }
const bigBtn: CSSProperties = { width: '100%', padding: '7px 0', border: 'none', borderRadius: 4, fontSize: 13, cursor: 'pointer' }
