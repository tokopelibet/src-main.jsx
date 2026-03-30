import React, { useMemo, useState } from 'react'
import * as XLSX from 'xlsx'
import { motion } from 'framer-motion'
import { Upload, Search, TrendingUp, Target, ShieldCheck, Flame, BarChart3, Calendar, RotateCcw } from 'lucide-react'
import { AreaChart, Area, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, BarChart, Bar, Legend } from 'recharts'

const TEMPLATE_COLUMNS = [
  'Ημερομηνία Άρθρου',
  'Ημερομηνία Αγώνα',
  'Ώρα',
  'Αγώνας',
  'Διοργάνωση',
  'SAFE',
  'VALUE',
  'Highlight',
  'Σκορ Ημιχρόνου',
  'SAFE Result',
  'VALUE Result',
]

const SAMPLE_ROWS = [
  {
    'Ημερομηνία Άρθρου': '2026-03-20',
    'Ημερομηνία Αγώνα': '2026-03-21',
    'Ώρα': '19:00',
    'Αγώνας': 'Team A - Team B',
    'Διοργάνωση': 'Super League',
    SAFE: '1.85',
    VALUE: '2.20',
    Highlight: 'Over 2.5',
    'Σκορ Ημιχρόνου': '1-0',
    'SAFE Result': 'WIN',
    'VALUE Result': 'LOSE',
  },
  {
    'Ημερομηνία Άρθρου': '2026-03-22',
    'Ημερομηνία Αγώνα': '2026-03-23',
    'Ώρα': '21:45',
    'Αγώνας': 'Team C - Team D',
    'Διοργάνωση': 'Serie A',
    SAFE: '1.72',
    VALUE: '2.65',
    Highlight: 'BTTS',
    'Σκορ Ημιχρόνου': '0-0',
    'SAFE Result': 'WIN',
    'VALUE Result': 'WIN',
  },
  {
    'Ημερομηνία Άρθρου': '2026-03-24',
    'Ημερομηνία Αγώνα': '2026-03-25',
    'Ώρα': '20:30',
    'Αγώνας': 'Team E - Team F',
    'Διοργάνωση': 'La Liga',
    SAFE: '1.95',
    VALUE: '3.10',
    Highlight: 'Home Win',
    'Σκορ Ημιχρόνου': '0-1',
    'SAFE Result': 'PUSH',
    'VALUE Result': 'LOSE',
  },
]

function normalizeResult(value) {
  const v = String(value ?? '').trim().toUpperCase()
  if (['WIN', 'W', 'GREEN'].includes(v)) return 'WIN'
  if (['LOSE', 'LOSS', 'L', 'RED'].includes(v)) return 'LOSE'
  if (['PUSH', 'VOID', 'REFUND'].includes(v)) return 'PUSH'
  return 'PENDING'
}

function parseOdd(value) {
  if (value == null) return null
  const cleaned = String(value).replace(',', '.').match(/[0-9]+(\.[0-9]+)?/)
  return cleaned ? Number(cleaned[0]) : null
}

function excelDateToISO(value) {
  if (typeof value === 'number') {
    const jsDate = new Date(Math.round((value - 25569) * 86400 * 1000))
    if (!Number.isNaN(jsDate.getTime())) return jsDate.toISOString().slice(0, 10)
  }
  if (!value) return ''
  const str = String(value).trim()
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str
  const parsed = new Date(str)
  if (!Number.isNaN(parsed.getTime())) return parsed.toISOString().slice(0, 10)
  return str
}

function resultToProfit(result, odd, stake = 1) {
  if (!odd) return 0
  if (result === 'WIN') return (odd - 1) * stake
  if (result === 'LOSE') return -stake
  return 0
}

function buildRows(rawRows) {
  return rawRows.map((row, index) => {
    const safeOdd = parseOdd(row.SAFE)
    const valueOdd = parseOdd(row.VALUE)
    const safeResult = normalizeResult(row['SAFE Result'])
    const valueResult = normalizeResult(row['VALUE Result'])

    return {
      id: `${index}-${row['Αγώνας'] || 'match'}`,
      articleDate: excelDateToISO(row['Ημερομηνία Άρθρου']),
      matchDate: excelDateToISO(row['Ημερομηνία Αγώνα']),
      time: row['Ώρα'] || '',
      match: row['Αγώνας'] || '',
      competition: row['Διοργάνωση'] || '',
      safePick: row.SAFE || '',
      valuePick: row.VALUE || '',
      highlight: row.Highlight || '',
      halftimeScore: row['Σκορ Ημιχρόνου'] || '',
      safeResult,
      valueResult,
      safeOdd,
      valueOdd,
      safeProfit: resultToProfit(safeResult, safeOdd),
      valueProfit: resultToProfit(valueResult, valueOdd),
    }
  })
}

function computeStats(rows) {
  const safeSettled = rows.filter((r) => r.safeResult !== 'PENDING')
  const valueSettled = rows.filter((r) => r.valueResult !== 'PENDING')

  const safeWins = safeSettled.filter((r) => r.safeResult === 'WIN').length
  const valueWins = valueSettled.filter((r) => r.valueResult === 'WIN').length

  const safeProfit = safeSettled.reduce((sum, r) => sum + r.safeProfit, 0)
  const valueProfit = valueSettled.reduce((sum, r) => sum + r.valueProfit, 0)

  return {
    totalMatches: rows.length,
    safeBets: safeSettled.length,
    valueBets: valueSettled.length,
    safeWins,
    valueWins,
    safeWinRate: safeSettled.length ? (safeWins / safeSettled.length) * 100 : 0,
    valueWinRate: valueSettled.length ? (valueWins / valueSettled.length) * 100 : 0,
    safeProfit,
    valueProfit,
    safeRoi: safeSettled.length ? (safeProfit / safeSettled.length) * 100 : 0,
    valueRoi: valueSettled.length ? (valueProfit / valueSettled.length) * 100 : 0,
  }
}

function buildTrend(rows) {
  const sorted = [...rows].sort((a, b) => String(a.matchDate).localeCompare(String(b.matchDate)))
  let safeCum = 0
  let valueCum = 0

  return sorted.map((r) => {
    safeCum += r.safeResult === 'PENDING' ? 0 : r.safeProfit
    valueCum += r.valueResult === 'PENDING' ? 0 : r.valueProfit
    return {
      date: r.matchDate || r.articleDate || '-',
      safe: Number(safeCum.toFixed(2)),
      value: Number(valueCum.toFixed(2)),
      match: r.match,
    }
  })
}

function buildCompetitionChart(rows) {
  const bucket = new Map()
  rows.forEach((row) => {
    const key = row.competition || 'Χωρίς διοργάνωση'
    const current = bucket.get(key) || { competition: key, safe: 0, value: 0, total: 0 }
    current.safe += row.safeProfit
    current.value += row.valueProfit
    current.total += 1
    bucket.set(key, current)
  })
  return [...bucket.values()].sort((a, b) => b.total - a.total).slice(0, 8)
}

function formatUnits(n) {
  const value = Number.isFinite(Number(n)) ? Number(n) : 0
  return `${value >= 0 ? '+' : ''}${value.toFixed(2)}u`
}

function formatPct(n) {
  const value = Number.isFinite(Number(n)) ? Number(n) : 0
  return `${value.toFixed(1)}%`
}

function readWorkbook(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = (evt) => {
      try {
        const data = evt.target?.result
        const workbook = XLSX.read(data, { type: 'array' })
        const preferredSheet = workbook.SheetNames.find((n) => n.toLowerCase().includes('καταγραφή')) || workbook.SheetNames[0]
        const worksheet = workbook.Sheets[preferredSheet]
        const rows = XLSX.utils.sheet_to_json(worksheet, { defval: '' })
        resolve(rows)
      } catch (err) {
        reject(err)
      }
    }
    reader.onerror = reject
    reader.readAsArrayBuffer(file)
  })
}

function KpiCard({ title, value, subvalue, icon: Icon }) {
  return (
    <div className="card kpi-card">
      <div>
        <div className="muted">{title}</div>
        <div className="kpi-value">{value}</div>
        <div className="muted small">{subvalue}</div>
      </div>
      <div className="icon-box"><Icon size={20} /></div>
    </div>
  )
}

export default function App() {
  const [rows, setRows] = useState(buildRows(SAMPLE_ROWS))
  const [query, setQuery] = useState('')
  const [competition, setCompetition] = useState('all')
  const [resultFilter, setResultFilter] = useState('all')
  const [sourceName, setSourceName] = useState('Demo data')
  const [view, setView] = useState('overview')

  const competitions = useMemo(() => ['all', ...new Set(rows.map((r) => r.competition).filter(Boolean))], [rows])

  const filteredRows = useMemo(() => {
    return rows.filter((row) => {
      const textOk = !query || [row.match, row.highlight, row.competition].join(' ').toLowerCase().includes(query.toLowerCase())
      const competitionOk = competition === 'all' || row.competition === competition
      const resultOk = resultFilter === 'all' || row.safeResult === resultFilter || row.valueResult === resultFilter
      return textOk && competitionOk && resultOk
    })
  }, [rows, query, competition, resultFilter])

  const stats = useMemo(() => computeStats(filteredRows), [filteredRows])
  const trendData = useMemo(() => buildTrend(filteredRows), [filteredRows])
  const competitionData = useMemo(() => buildCompetitionChart(filteredRows), [filteredRows])

  async function handleFile(event) {
    const file = event.target.files?.[0]
    if (!file) return
    const imported = await readWorkbook(file)
    setRows(buildRows(imported))
    setSourceName(file.name)
  }

  function resetDemo() {
    setRows(buildRows(SAMPLE_ROWS))
    setSourceName('Demo data')
    setQuery('')
    setCompetition('all')
    setResultFilter('all')
  }

  return (
    <div className="page-shell">
      <div className="container">
        <motion.div initial={{ opacity: 0, y: 14 }} animate={{ opacity: 1, y: 0 }} transition={{ duration: 0.35 }} className="hero-grid">
          <section className="hero-card dark-card">
            <span className="badge">Market History Auto</span>
            <h1>SAFE / VALUE dashboard για Blogger</h1>
            <p>
              Φόρτωσε το Excel σου και δες win rate, ROI, cumulative profit και πλήρες history των picks σου.
            </p>
          </section>

          <section className="card upload-card">
            <h3>Import αρχείου</h3>
            <p className="muted">Υποστηρίζει Excel ή CSV. Ψάχνει φύλλο με όνομα που περιέχει το “Καταγραφή”.</p>
            <label className="upload-btn">
              <Upload size={18} />
              Φόρτωσε spreadsheet
              <input type="file" accept=".xlsx,.xls,.csv" hidden onChange={handleFile} />
            </label>
            <button className="secondary-btn" onClick={resetDemo}><RotateCcw size={16} /> Επαναφορά demo</button>
            <div className="source-box">
              <strong>Πηγή:</strong>
              <span>{sourceName}</span>
            </div>
          </section>
        </motion.div>

        <section className="kpi-grid">
          <KpiCard title="Σύνολο αγώνων" value={stats.totalMatches} subvalue="φορτωμένες εγγραφές" icon={Calendar} />
          <KpiCard title="SAFE" value={formatUnits(stats.safeProfit)} subvalue={`Win rate ${formatPct(stats.safeWinRate)} • ROI ${formatPct(stats.safeRoi)}`} icon={ShieldCheck} />
          <KpiCard title="VALUE" value={formatUnits(stats.valueProfit)} subvalue={`Win rate ${formatPct(stats.valueWinRate)} • ROI ${formatPct(stats.valueRoi)}`} icon={Flame} />
          <KpiCard title="Settled picks" value={stats.safeBets + stats.valueBets} subvalue={`${stats.safeBets} SAFE • ${stats.valueBets} VALUE`} icon={Target} />
        </section>

        <section className="card filters-card">
          <div className="search-wrap">
            <Search size={16} className="search-icon" />
            <input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="Αναζήτηση σε αγώνα, highlight, διοργάνωση" />
          </div>
          <select value={competition} onChange={(e) => setCompetition(e.target.value)}>
            {competitions.map((item) => <option key={item} value={item}>{item === 'all' ? 'Όλες οι διοργανώσεις' : item}</option>)}
          </select>
          <select value={resultFilter} onChange={(e) => setResultFilter(e.target.value)}>
            <option value="all">Όλα τα αποτελέσματα</option>
            <option value="WIN">WIN</option>
            <option value="LOSE">LOSE</option>
            <option value="PUSH">PUSH</option>
            <option value="PENDING">PENDING</option>
          </select>
        </section>

        <section className="tabs">
          <button className={view === 'overview' ? 'tab active' : 'tab'} onClick={() => setView('overview')}>Overview</button>
          <button className={view === 'performance' ? 'tab active' : 'tab'} onClick={() => setView('performance')}>Performance</button>
          <button className={view === 'history' ? 'tab active' : 'tab'} onClick={() => setView('history')}>History</button>
        </section>

        {view === 'overview' && (
          <section className="charts-grid">
            <div className="card chart-card">
              <div className="card-title"><TrendingUp size={18} /> Cumulative profit</div>
              <div className="chart-height">
                <ResponsiveContainer width="100%" height="100%">
                  <AreaChart data={trendData}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="date" />
                    <YAxis />
                    <Tooltip />
                    <Legend />
                    <Area type="monotone" dataKey="safe" name="SAFE" fillOpacity={0.2} />
                    <Area type="monotone" dataKey="value" name="VALUE" fillOpacity={0.2} />
                  </AreaChart>
                </ResponsiveContainer>
              </div>
            </div>

            <div className="card chart-card">
              <div className="card-title"><BarChart3 size={18} /> Πάνω διοργανώσεις</div>
              <div className="chart-height">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={competitionData} layout="vertical" margin={{ left: 30 }}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis type="number" />
                    <YAxis type="category" dataKey="competition" width={110} />
                    <Tooltip />
                    <Legend />
                    <Bar dataKey="safe" name="SAFE" />
                    <Bar dataKey="value" name="VALUE" />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          </section>
        )}

        {view === 'performance' && (
          <section className="snapshots-grid">
            <div className="card">
              <div className="card-title">SAFE snapshot</div>
              <div className="mini-grid">
                <div className="mini-box"><span>Bets</span><strong>{stats.safeBets}</strong></div>
                <div className="mini-box"><span>Wins</span><strong>{stats.safeWins}</strong></div>
                <div className="mini-box"><span>Win rate</span><strong>{formatPct(stats.safeWinRate)}</strong></div>
                <div className="mini-box"><span>ROI</span><strong>{formatPct(stats.safeRoi)}</strong></div>
              </div>
            </div>
            <div className="card">
              <div className="card-title">VALUE snapshot</div>
              <div className="mini-grid">
                <div className="mini-box"><span>Bets</span><strong>{stats.valueBets}</strong></div>
                <div className="mini-box"><span>Wins</span><strong>{stats.valueWins}</strong></div>
                <div className="mini-box"><span>Win rate</span><strong>{formatPct(stats.valueWinRate)}</strong></div>
                <div className="mini-box"><span>ROI</span><strong>{formatPct(stats.valueRoi)}</strong></div>
              </div>
            </div>
          </section>
        )}

        {view === 'history' && (
          <section className="card table-card">
            <div className="card-title">Αναλυτικό history</div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Ημερομηνία</th>
                    <th>Αγώνας</th>
                    <th>Διοργάνωση</th>
                    <th>SAFE</th>
                    <th>SAFE Result</th>
                    <th>VALUE</th>
                    <th>VALUE Result</th>
                    <th>Highlight</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredRows.map((row) => (
                    <tr key={row.id}>
                      <td>{row.matchDate || row.articleDate || '-'}</td>
                      <td>{row.match || '-'}</td>
                      <td>{row.competition || '-'}</td>
                      <td>{row.safePick || '-'}</td>
                      <td><span className="pill">{row.safeResult}</span></td>
                      <td>{row.valuePick || '-'}</td>
                      <td><span className="pill">{row.valueResult}</span></td>
                      <td>{row.highlight || '-'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        )}

        <section className="card template-card">
          <div className="card-title">Template mapping</div>
          <p className="muted">Το app περιμένει τις παρακάτω στήλες:</p>
          <div className="chips">
            {TEMPLATE_COLUMNS.map((col) => <span className="chip" key={col}>{col}</span>)}
          </div>
        </section>
      </div>
    </div>
  )
}
