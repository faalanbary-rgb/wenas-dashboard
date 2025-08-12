import React, { useMemo, useState } from 'react'
import { motion } from 'framer-motion'
import {
  LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer,
  BarChart, Bar, PieChart, Pie, Cell
} from 'recharts'
import * as XLSX from 'xlsx'

const seedBookings = [
  { CheckInDate: '2025-01-05', Nights: 3, ADR: 420, Revenue: 1260, Platform: 'Airbnb', Property: 'WENAS-101', GuestName: 'Guest-1234', Status: 'Completed' },
  { CheckInDate: '2025-01-18', Nights: 2, ADR: 520, Revenue: 1040, Platform: 'Booking', Property: 'WENAS-202', GuestName: 'Guest-2719', Status: 'Completed' },
  { CheckInDate: '2025-02-02', Nights: 4, ADR: 610, Revenue: 2440, Platform: 'Airbnb', Property: 'WENAS-303', GuestName: 'Guest-7811', Status: 'Completed' },
  { CheckInDate: '2025-02-14', Nights: 1, ADR: 350, Revenue: 0, Platform: 'Direct', Property: 'WENAS-101', GuestName: 'Guest-5510', Status: 'Cancelled' },
  { CheckInDate: '2025-03-09', Nights: 5, ADR: 490, Revenue: 2450, Platform: 'Airbnb', Property: 'WENAS-202', GuestName: 'Guest-3351', Status: 'Confirmed' },
  { CheckInDate: '2025-03-21', Nights: 2, ADR: 560, Revenue: 1120, Platform: 'Direct', Property: 'WENAS-303', GuestName: 'Guest-9123', Status: 'Completed' },
]

const seedExpenses = [
  { Date: '2025-01-07', Category: 'Rent', Vendor: 'Landlord', Property: 'WENAS-101', Amount: 5200 },
  { Date: '2025-01-14', Category: 'Cleaning', Vendor: 'Vendor X', Property: 'WENAS-202', Amount: 880 },
  { Date: '2025-02-11', Category: 'Utilities', Vendor: 'Electric Co', Property: 'WENAS-101', Amount: 1350 },
  { Date: '2025-02-18', Category: 'Maintenance', Vendor: 'FixIt', Property: 'WENAS-303', Amount: 1200 },
  { Date: '2025-03-05', Category: 'Consumables', Vendor: 'Market', Property: 'WENAS-202', Amount: 640 },
  { Date: '2025-03-24', Category: 'Rent', Vendor: 'Landlord', Property: 'WENAS-303', Amount: 6000 },
]

const properties = ['All', 'WENAS-101', 'WENAS-202', 'WENAS-303']
const platforms = ['All', 'Airbnb', 'Booking', 'Direct']

function monthKey(d) {
  const dt = new Date(d)
  const m = String(dt.getMonth() + 1).padStart(2, '0')
  return `${dt.getFullYear()}-${m}`
}
function currency(n) {
  return new Intl.NumberFormat('en-US', { maximumFractionDigits: 0 }).format(n || 0)
}

export default function App() {
  const [bookings, setBookings] = useState(seedBookings)
  const [expenses, setExpenses] = useState(seedExpenses)
  const [property, setProperty] = useState('All')
  const [platform, setPlatform] = useState('All')
  const [query, setQuery] = useState('')
  const [tab, setTab] = useState('overview')

  const filteredBookings = useMemo(() => {
    return bookings.filter(b => {
      const propOk = property === 'All' || b.Property === property
      const platOk = platform === 'All' || b.Platform === platform
      const q = query.toLowerCase()
      const qOk = !q || Object.values(b).join(' ').toLowerCase().includes(q)
      return propOk && platOk && qOk
    })
  }, [bookings, property, platform, query])

  const filteredExpenses = useMemo(() => {
    return expenses.filter(e => {
      const propOk = property === 'All' || e.Property === property
      const q = query.toLowerCase()
      const qOk = !q || Object.values(e).join(' ').toLowerCase().includes(q)
      return propOk && qOk
    })
  }, [expenses, property, query])

  const monthly = useMemo(() => {
    const byMonth = {}
    filteredBookings.forEach(b => {
      const k = monthKey(b.CheckInDate)
      const rev = b.Status === 'Cancelled' ? 0 : (b.Revenue || (b.ADR * b.Nights))
      byMonth[k] = byMonth[k] || { Month: k, TotalRevenue: 0, TotalExpenses: 0 }
      byMonth[k].TotalRevenue += rev
    })
    filteredExpenses.forEach(e => {
      const k = monthKey(e.Date)
      byMonth[k] = byMonth[k] || { Month: k, TotalRevenue: 0, TotalExpenses: 0 }
      byMonth[k].TotalExpenses += e.Amount || 0
    })
    const rows = Object.values(byMonth).sort((a, b) => a.Month.localeCompare(b.Month))
    return rows.map(r => ({ ...r, Profit: (r.TotalRevenue || 0) - (r.TotalExpenses || 0) }))
  }, [filteredBookings, filteredExpenses])

  const kpis = useMemo(() => {
    const totalRevenue = monthly.reduce((s, r) => s + (r.TotalRevenue || 0), 0)
    const totalExpenses = monthly.reduce((s, r) => s + (r.TotalExpenses || 0), 0)
    const profit = totalRevenue - totalExpenses
    const bookingsCount = filteredBookings.filter(b => b.Status !== 'Cancelled').length
    return { totalRevenue, totalExpenses, profit, bookingsCount }
  }, [monthly, filteredBookings])

  const revenueByPlatform = useMemo(() => {
    const map = {}
    filteredBookings.forEach(b => {
      const rev = b.Status === 'Cancelled' ? 0 : (b.Revenue || b.ADR * b.Nights)
      map[b.Platform] = (map[b.Platform] || 0) + rev
    })
    return Object.entries(map).map(([name, value]) => ({ name, value }))
  }, [filteredBookings])

  const COLORS = ['#111827', '#94a3b8', '#2563eb', '#06b6d4', '#10b981', '#f59e0b']

  function exportToExcel() {
    const wb = XLSX.utils.book_new()
    const bookingsSheet = XLSX.utils.json_to_sheet(bookings)
    const expensesSheet = XLSX.utils.json_to_sheet(expenses)
    const summarySheet = XLSX.utils.json_to_sheet(monthly)
    XLSX.utils.book_append_sheet(wb, bookingsSheet, 'Bookings_Data')
    XLSX.utils.book_append_sheet(wb, expensesSheet, 'Expenses_Data')
    XLSX.utils.book_append_sheet(wb, summarySheet, 'Summary')
    XLSX.writeFile(wb, `WENAS_Dashboard_${new Date().toISOString().slice(0,10)}.xlsx`)
  }

  function addBookingQuick() {
    const row = { CheckInDate: new Date().toISOString().slice(0,10), Nights: 2, ADR: 450, Revenue: 900, Platform: 'Airbnb', Property: 'WENAS-101', GuestName: `Guest-${Math.floor(Math.random()*9000+1000)}`, Status: 'Confirmed' }
    setBookings([row, ...bookings])
  }
  function addExpenseQuick() {
    const row = { Date: new Date().toISOString().slice(0,10), Category: 'Cleaning', Vendor: 'Vendor X', Property: 'WENAS-101', Amount: 750 }
    setExpenses([row, ...expenses])
  }

  return (
    <div className="min-h-screen bg-[rgb(245,246,248)] text-gray-900">
      <div className="sticky top-0 z-40 backdrop-blur bg-white/80 border-b border-gray-200">
        <div className="mx-auto max-w-7xl px-4 sm:px-6 lg:px-8 h-14 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-6 h-6 rounded-full bg-black" />
            <span className="font-semibold tracking-tight">WENAS Dashboard</span>
          </div>
          <div className="flex items-center gap-2">
            <select value={property} onChange={e=>setProperty(e.target.value)} className="h-9 px-3 rounded-xl border border-gray-300 bg-white">
              {properties.map(p => <option key={p} value={p}>{p}</option>)}
            </select>
            <select value={platform} onChange={e=>setPlatform(e.target.value)} className="h-9 px-3 rounded-xl border border-gray-300 bg-white">
              {platforms.map(p => <option key={p} value={p}>{p}</option>)}
            </select>
            <input value={query} onChange={e=>setQuery(e.target.value)} placeholder="Search…" className="h-9 px-3 rounded-xl border border-gray-300 bg-white w-48" />
            <button onClick={exportToExcel} className="h-9 px-4 rounded-2xl bg-black text-white hover:bg-gray-900">Export Excel</button>
          </div>
        </div>
      </div>

      <header className="mx-auto max-w-7xl px-4 sm:px-6 lg:px-8 py-8">
        <motion.h1 initial={{opacity:0, y:10}} animate={{opacity:1,y:0}} transition={{duration:0.5}} className="text-2xl sm:text-3xl font-semibold tracking-tight">Bookings, Expenses & Profit</motion.h1>
        <p className="text-sm text-gray-500 mt-1">Apple‑inspired, fast and clean. Update data → charts update instantly → export to Excel anytime.</p>
      </header>

      <section className="mx-auto max-w-7xl px-4 sm:px-6 lg:px-8 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <KPI title="Total Revenue" value={`SAR ${currency(kpis.totalRevenue)}`} />
        <KPI title="Total Expenses" value={`SAR ${currency(kpis.totalExpenses)}`} />
        <KPI title="Profit" value={`SAR ${currency(kpis.profit)}`} positive={kpis.profit >= 0} />
        <KPI title="Bookings" value={currency(kpis.bookingsCount)} />
      </section>

      <section className="mx-auto max-w-7xl px-4 sm:px-6 lg:px-8 mt-6 grid grid-cols-1 lg:grid-cols-3 gap-4">
        <Card className="col-span-2">
          <h3 className="font-medium mb-2">Monthly Revenue vs Expenses</h3>
          <div className="h-72">
            <ResponsiveContainer>
              <LineChart data={monthly}>
                <CartesianGrid strokeDasharray="3 3" />
                <XAxis dataKey="Month" />
                <YAxis />
                <Tooltip formatter={(v) => `SAR ${currency(Number(v))}`} />
                <Legend />
                <Line type="monotone" dataKey="TotalRevenue" name="Revenue" stroke="#111827" dot={false} />
                <Line type="monotone" dataKey="TotalExpenses" name="Expenses" stroke="#94a3b8" dot={false} />
              </LineChart>
            </ResponsiveContainer>
          </div>
        </Card>

        <Card>
          <h3 className="font-medium mb-2">Profit by Month</h3>
          <div className="h-72">
            <ResponsiveContainer>
              <BarChart data={monthly}>
                <CartesianGrid strokeDasharray="3 3" />
                <XAxis dataKey="Month" />
                <YAxis />
                <Tooltip formatter={(v) => `SAR ${currency(Number(v))}`} />
                <Bar dataKey="Profit" name="Profit" fill="#111827" radius={[8,8,0,0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </Card>

        <Card>
          <h3 className="font-medium mb-2">Revenue by Platform</h3>
          <div className="h-72">
            <ResponsiveContainer>
              <PieChart>
                <Pie data={revenueByPlatform} dataKey="value" nameKey="name" outerRadius={100}>
                  {revenueByPlatform.map((entry, index) => (
                    <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                  ))}
                </Pie>
                <Tooltip formatter={(v) => `SAR ${currency(Number(v))}`} />
                <Legend />
              </PieChart>
            </ResponsiveContainer>
          </div>
        </Card>
      </section>

      <section className="mx-auto max-w-7xl px-4 sm:px-6 lg:px-8 mt-6">
        <div className="flex gap-2 mb-3">
          <button onClick={()=>setTab('overview')} className={`h-9 px-4 rounded-2xl border ${tab==='overview'?'bg-black text-white border-black':'bg-white text-gray-700 border-gray-300'}`}>Overview</button>
          <button onClick={()=>setTab('bookings')} className={`h-9 px-4 rounded-2xl border ${tab==='bookings'?'bg-black text-white border-black':'bg-white text-gray-700 border-gray-300'}`}>Bookings</button>
          <button onClick={()=>setTab('expenses')} className={`h-9 px-4 rounded-2xl border ${tab==='expenses'?'bg-black text-white border-black':'bg-white text-gray-700 border-gray-300'}`}>Expenses</button>
          <div className="ml-auto flex gap-2">
            <button onClick={addBookingQuick} className="h-9 px-4 rounded-2xl border border-gray-300 bg-white">+ Quick Booking</button>
            <button onClick={addExpenseQuick} className="h-9 px-4 rounded-2xl border border-gray-300 bg-white">+ Quick Expense</button>
          </div>
        </div>
        {tab==='overview' && (
          <div className="text-sm text-gray-600 bg-white rounded-2xl shadow-sm border border-gray-200 p-4">
            • عدّل بيانات الحجوزات والمصروفات، والرسوم تتحدّث مباشرة. • زر <b>Export Excel</b> يصدّر الجداول الحالية إلى ملف Excel يحوي: Bookings_Data / Expenses_Data / Summary.
          </div>
        )}
        {tab==='bookings' && (
          <DataTable columns={["CheckInDate","Nights","ADR","Revenue","Platform","Property","GuestName","Status"]} rows={filteredBookings} />
        )}
        {tab==='expenses' && (
          <DataTable columns={["Date","Category","Vendor","Property","Amount"]} rows={filteredExpenses} />
        )}
      </section>

      <footer className="mx-auto max-w-7xl px-4 sm:px-6 lg:px-8 py-10 text-center text-xs text-gray-400">
        Built for WENAS • Apple‑inspired UI • Tailwind + Recharts • Export to Excel
      </footer>
    </div>
  )
}

function KPI({ title, value, positive = true }) {
  return (
    <div className="rounded-2xl shadow-sm border border-gray-200 bg-white">
      <div className="p-4">
        <div className="text-sm text-gray-500">{title}</div>
        <div className="text-2xl font-semibold mt-1">{value}</div>
        <div className={`text-xs mt-1 ${positive ? 'text-emerald-600' : 'text-rose-600'}`}>{positive ? '● Good' : '● Watch'}</div>
      </div>
    </div>
  )
}

function Card({ children, className='' }) {
  return (
    <div className={`rounded-2xl shadow-sm border border-gray-200 bg-white p-4 ${className}`}>{children}</div>
  )
}

function DataTable({ columns, rows }) {
  return (
    <div className="overflow-x-auto rounded-2xl border border-gray-200 bg-white">
      <table className="min-w-full text-sm">
        <thead>
          <tr className="bg-gray-50 text-gray-600">
            {columns.map(c => (
              <th key={c} className="px-3 py-2 text-left font-medium">{c}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.map((r, idx) => (
            <tr key={idx} className="border-t border-gray-100 hover:bg-gray-50">
              {columns.map(c => (
                <td key={c} className="px-3 py-2 whitespace-nowrap">{String(r[c] ?? '')}</td>
              ))}
            </tr>
          ))}
          {rows.length === 0 && (
            <tr>
              <td className="px-3 py-6 text-center text-gray-400" colSpan={columns.length}>No data</td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  )
}