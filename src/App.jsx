import { useState, useMemo, useCallback } from 'react'
import { LineChart, Line, BarChart, Bar, PieChart, Pie, Cell, Area, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, ComposedChart } from 'recharts'
import * as XLSX from 'xlsx'

export default function App() {
  const [viewMode, setViewMode] = useState('desktop')
  const isMobile = viewMode === 'mobile'

  const [inputs, setInputs] = useState({
    monthlyCustomers: 45, alterationMix: 60, shirtMix: 25, suitMix: 8, otherMix: 7,
    alterationPrice: 35, shirtPrice: 285, suitPrice: 1200, otherPrice: 150,
    rent: 1800, utilities: 250, insurance: 200, supplies: 400, ownerSalary: 4000,
    fabricCostPct: 30, laborCostPct: 25, marketingBudget: 500, costPerClick: 2.5,
    clickToLeadPct: 8, leadToCustomerPct: 25, retentionPct: 65, referralPct: 15,
    customerLifetime: 3, visitsPerYear: 4,
  })

  const [seasonality, setSeasonality] = useState([0.85, 0.90, 1.10, 1.15, 1.20, 0.95, 0.85, 0.90, 1.00, 1.10, 1.15, 1.30])
  const [activeTab, setActiveTab] = useState('dashboard')
  const [importStatus, setImportStatus] = useState(null)
  const [isDragging, setIsDragging] = useState(false)

  const calc = useMemo(() => {
    const i = inputs
    const alterationCustomers = Math.round(i.monthlyCustomers * i.alterationMix / 100)
    const shirtCustomers = Math.round(i.monthlyCustomers * i.shirtMix / 100)
    const suitCustomers = Math.round(i.monthlyCustomers * i.suitMix / 100)
    const otherCustomers = Math.round(i.monthlyCustomers * i.otherMix / 100)
    
    const alterationRevenue = alterationCustomers * i.alterationPrice
    const shirtRevenue = shirtCustomers * i.shirtPrice
    const suitRevenue = suitCustomers * i.suitPrice
    const otherRevenue = otherCustomers * i.otherPrice
    const totalRevenue = alterationRevenue + shirtRevenue + suitRevenue + otherRevenue
    
    const customRevenue = shirtRevenue + suitRevenue + otherRevenue
    const fabricCost = customRevenue * i.fabricCostPct / 100
    const laborCost = alterationRevenue * i.laborCostPct / 100
    const totalCOGS = fabricCost + laborCost
    
    const grossProfit = totalRevenue - totalCOGS
    const grossMargin = totalRevenue > 0 ? grossProfit / totalRevenue : 0
    const totalOpEx = i.rent + i.utilities + i.insurance + i.supplies + i.ownerSalary + i.marketingBudget
    const netProfit = grossProfit - totalOpEx
    const netMargin = totalRevenue > 0 ? netProfit / totalRevenue : 0
    
    const clicks = i.marketingBudget / i.costPerClick
    const leads = clicks * i.clickToLeadPct / 100
    const newCustomers = leads * i.leadToCustomerPct / 100
    const cpa = newCustomers > 0 ? i.marketingBudget / newCustomers : 0
    
    const avgOrderValue = i.monthlyCustomers > 0 ? totalRevenue / i.monthlyCustomers : 0
    const annualRevenuePerCustomer = avgOrderValue * i.visitsPerYear
    const customerLTV = annualRevenuePerCustomer * i.customerLifetime * (i.retentionPct / 100)
    const ltvCacRatio = cpa > 0 ? customerLTV / cpa : 0
    const monthsToPayback = avgOrderValue > 0 ? cpa / avgOrderValue : 0
    
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
    const monthlyProjection = months.map((month, idx) => {
      const factor = seasonality[idx]
      const customers = Math.round(i.monthlyCustomers * factor)
      const revenue = customers * avgOrderValue
      const variableCosts = revenue * 0.35
      const fixedCosts = i.rent + i.utilities + i.insurance + i.supplies + i.ownerSalary
      const marketing = i.marketingBudget
      const totalCosts = variableCosts + fixedCosts + marketing
      const profit = revenue - totalCosts
      return { month, factor, customers, revenue, variableCosts, fixedCosts, marketing, totalCosts, profit }
    })
    
    const annualRevenue = monthlyProjection.reduce((sum, m) => sum + m.revenue, 0)
    const annualCosts = monthlyProjection.reduce((sum, m) => sum + m.totalCosts, 0)
    const annualProfit = monthlyProjection.reduce((sum, m) => sum + m.profit, 0)
    
    return {
      alterationCustomers, shirtCustomers, suitCustomers, otherCustomers,
      alterationRevenue, shirtRevenue, suitRevenue, otherRevenue, totalRevenue,
      fabricCost, laborCost, totalCOGS, totalOpEx,
      grossProfit, grossMargin, netProfit, netMargin,
      clicks, leads, newCustomers, cpa,
      avgOrderValue, annualRevenuePerCustomer, customerLTV, ltvCacRatio, monthsToPayback,
      monthlyProjection, annualRevenue, annualCosts, annualProfit,
    }
  }, [inputs, seasonality])

  const handleFileImport = useCallback((file) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result)
        const workbook = XLSX.read(data, { type: 'array' })
        const sheetName = workbook.SheetNames.find(n => n.toLowerCase().includes('input')) || workbook.SheetNames[0]
        const sheet = workbook.Sheets[sheetName]
        const getCell = (cell) => { const c = sheet[cell]; return c ? (typeof c.v === 'number' ? c.v : parseFloat(c.v) || 0) : 0 }
        
        setInputs({
          monthlyCustomers: getCell('B5') || 45, alterationMix: getCell('B6') || 60,
          shirtMix: getCell('B7') || 25, suitMix: getCell('B8') || 8, otherMix: getCell('B9') || 7,
          alterationPrice: getCell('B10') || 35, shirtPrice: getCell('B11') || 285,
          suitPrice: getCell('B12') || 1200, otherPrice: getCell('B13') || 150,
          rent: getCell('B14') || 1800, utilities: getCell('B15') || 250,
          insurance: getCell('B16') || 200, supplies: getCell('B17') || 400,
          ownerSalary: getCell('B18') || 4000, fabricCostPct: getCell('B19') || 30,
          laborCostPct: getCell('B20') || 25, marketingBudget: getCell('B21') || 500,
          costPerClick: getCell('B22') || 2.5, clickToLeadPct: getCell('B23') || 8,
          leadToCustomerPct: getCell('B24') || 25, retentionPct: getCell('B25') || 65,
          referralPct: getCell('B26') || 15, customerLifetime: getCell('B27') || 3,
          visitsPerYear: getCell('B28') || 4,
        })
        setImportStatus({ success: true, message: `Imported from "${sheetName}"` })
        setTimeout(() => setImportStatus(null), 3000)
      } catch (err) {
        setImportStatus({ success: false, message: `Import failed: ${err.message}` })
        setTimeout(() => setImportStatus(null), 5000)
      }
    }
    reader.readAsArrayBuffer(file)
  }, [])

  const handleExport = useCallback(() => {
    const wb = XLSX.utils.book_new()
    const i = inputs
    const c = calc
    
    const inputsData = [
      ['MICHAEL IJI - FINANCIAL MODEL'], ['Blue values = inputs'], [],
      ['Assumption', 'Value', 'Unit'],
      ['Monthly Customers', i.monthlyCustomers, 'customers'],
      ['Alteration Mix %', i.alterationMix, '%'],
      ['Custom Shirt Mix %', i.shirtMix, '%'],
      ['Custom Suit Mix %', i.suitMix, '%'],
      ['Other Mix %', i.otherMix, '%'],
      ['Avg Alteration Price', i.alterationPrice, '$'],
      ['Avg Shirt Price', i.shirtPrice, '$'],
      ['Avg Suit Price', i.suitPrice, '$'],
      ['Avg Other Price', i.otherPrice, '$'],
      ['Monthly Rent', i.rent, '$'],
      ['Monthly Utilities', i.utilities, '$'],
      ['Monthly Insurance', i.insurance, '$'],
      ['Monthly Supplies', i.supplies, '$'],
      ['Owner Salary', i.ownerSalary, '$'],
      ['Fabric Cost %', i.fabricCostPct, '%'],
      ['Labor Cost %', i.laborCostPct, '%'],
      ['Marketing Budget', i.marketingBudget, '$'],
      ['Cost Per Click', i.costPerClick, '$'],
      ['Click-to-Lead %', i.clickToLeadPct, '%'],
      ['Lead-to-Customer %', i.leadToCustomerPct, '%'],
      ['Retention %', i.retentionPct, '%'],
      ['Referral %', i.referralPct, '%'],
      ['Customer Lifetime', i.customerLifetime, 'years'],
      ['Visits/Year', i.visitsPerYear, 'visits'],
    ]
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(inputsData), 'Inputs')
    
    const projData = [
      ['12-MONTH PROJECTION'], [],
      ['Metric', ...c.monthlyProjection.map(m => m.month), 'TOTAL'],
      ['Customers', ...c.monthlyProjection.map(m => m.customers), c.monthlyProjection.reduce((s,m) => s+m.customers, 0)],
      ['Revenue', ...c.monthlyProjection.map(m => m.revenue), c.annualRevenue],
      ['Costs', ...c.monthlyProjection.map(m => m.totalCosts), c.annualCosts],
      ['Profit', ...c.monthlyProjection.map(m => m.profit), c.annualProfit],
    ]
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(projData), 'Projection')
    
    XLSX.writeFile(wb, 'michael_iji_model.xlsx')
  }, [inputs, calc])

  const updateInput = (key, value) => setInputs(prev => ({ ...prev, [key]: parseFloat(value) || 0 }))
  const updateSeasonality = (idx, value) => setSeasonality(prev => { const n = [...prev]; n[idx] = parseFloat(value) || 1; return n })
  
  const fmt = (n) => '$' + Math.round(n).toLocaleString()
  const fmtPct = (n) => (n * 100).toFixed(1) + '%'

  const revenueBreakdown = [
    { name: 'Alterations', value: calc.alterationRevenue, color: '#1a365d' },
    { name: 'Shirts', value: calc.shirtRevenue, color: '#c9a227' },
    { name: 'Suits', value: calc.suitRevenue, color: '#2d3748' },
    { name: 'Other', value: calc.otherRevenue, color: '#718096' },
  ]

  const scenarioData = [
    { name: 'Current', revenue: calc.totalRevenue, profit: calc.netProfit },
    { name: '+10 Cust', revenue: calc.totalRevenue + (10 * calc.avgOrderValue), profit: calc.netProfit + (10 * calc.avgOrderValue * 0.45) },
    { name: '+20 Cust', revenue: calc.totalRevenue + (20 * calc.avgOrderValue), profit: calc.netProfit + (20 * calc.avgOrderValue * 0.45) },
    { name: '2x Suits', revenue: calc.totalRevenue + calc.suitRevenue, profit: calc.netProfit + (calc.suitRevenue * 0.55) },
  ]

  const styles = {
    card: { background: 'rgba(26, 54, 93, 0.2)', border: '1px solid rgba(201, 162, 39, 0.2)', borderRadius: '8px', padding: isMobile ? '12px' : '16px', marginBottom: isMobile ? '12px' : '16px' },
    cardTitle: { fontSize: isMobile ? '13px' : '14px', fontWeight: '600', color: '#c9a227', margin: '0 0 12px', letterSpacing: '0.05em' },
    tooltip: { background: '#1a202c', border: '1px solid #c9a227', borderRadius: '4px', fontSize: '12px' },
    th: { textAlign: 'left', padding: '6px', color: '#a0aec0', fontSize: '11px', fontWeight: 'bold' },
    td: { padding: '5px 6px' },
    tdNum: { padding: '5px 6px', textAlign: 'right', fontFamily: 'monospace' },
  }

  const InputRow = ({ label, value, onChange, prefix, suffix, step }) => (
    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '6px' }}>
      <label style={{ fontSize: isMobile ? '11px' : '12px', color: '#a0aec0' }}>{label}</label>
      <div style={{ display: 'flex', alignItems: 'center', gap: '3px' }}>
        {prefix && <span style={{ color: '#718096', fontSize: '12px' }}>{prefix}</span>}
        <input type="number" value={value} step={step || "1"} onChange={(e) => onChange(e.target.value)} 
          style={{ width: isMobile ? '60px' : '70px', background: 'rgba(45, 55, 72, 0.5)', border: '1px solid rgba(201, 162, 39, 0.3)', borderRadius: '4px', padding: '5px 6px', color: '#3182ce', fontSize: isMobile ? '12px' : '13px', textAlign: 'right' }} />
        {suffix && <span style={{ color: '#718096', fontSize: '12px' }}>{suffix}</span>}
      </div>
    </div>
  )

  return (
    <div 
      style={{ minHeight: '100vh', background: 'linear-gradient(135deg, #0f1419 0%, #1a202c 50%, #171923 100%)', color: '#e2e8f0', fontFamily: 'system-ui, sans-serif', fontSize: isMobile ? '13px' : '14px', maxWidth: isMobile ? '420px' : '100%', margin: '0 auto' }}
      onDragOver={(e) => { e.preventDefault(); setIsDragging(true) }}
      onDragLeave={() => setIsDragging(false)}
      onDrop={(e) => { e.preventDefault(); setIsDragging(false); const f = e.dataTransfer.files[0]; if (f && f.name.match(/\.xlsx?$/)) handleFileImport(f) }}
    >
      {isDragging && (
        <div style={{ position: 'fixed', inset: 0, background: 'rgba(201, 162, 39, 0.2)', border: '4px dashed #c9a227', zIndex: 1000, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
          <div style={{ fontSize: '24px', color: '#c9a227' }}>📊 Drop Excel file to import</div>
        </div>
      )}

      <header style={{ background: 'linear-gradient(90deg, #1a365d 0%, #0f1419 100%)', borderBottom: '2px solid #c9a227', padding: isMobile ? '12px' : '16px', display: 'flex', flexDirection: isMobile ? 'column' : 'row', justifyContent: 'space-between', alignItems: isMobile ? 'stretch' : 'center', gap: '12px' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <div>
            <h1 style={{ fontSize: isMobile ? '18px' : '21px', fontWeight: '300', letterSpacing: '0.15em', color: '#c9a227', margin: 0 }}>MICHAEL IJI</h1>
            <p style={{ fontSize: '9px', letterSpacing: '0.1em', color: '#a0aec0', marginTop: '3px' }}>FINANCIAL MODEL</p>
          </div>
          {isMobile && (
            <div style={{ display: 'flex', background: 'rgba(0,0,0,0.4)', borderRadius: '20px', padding: '3px', border: '1px solid rgba(201, 162, 39, 0.3)' }}>
              <button onClick={() => setViewMode('mobile')} style={{ padding: '6px 12px', borderRadius: '18px', border: 'none', background: viewMode === 'mobile' ? '#c9a227' : 'transparent', color: viewMode === 'mobile' ? '#0f1419' : '#718096', cursor: 'pointer', fontSize: '11px', fontWeight: viewMode === 'mobile' ? '600' : '400' }}>📱</button>
              <button onClick={() => setViewMode('desktop')} style={{ padding: '6px 12px', borderRadius: '18px', border: 'none', background: viewMode === 'desktop' ? '#c9a227' : 'transparent', color: viewMode === 'desktop' ? '#0f1419' : '#718096', cursor: 'pointer', fontSize: '11px', fontWeight: viewMode === 'desktop' ? '600' : '400' }}>🖥️</button>
            </div>
          )}
        </div>
        <div style={{ display: 'flex', gap: '8px', alignItems: 'center', justifyContent: isMobile ? 'space-between' : 'flex-end' }}>
          {!isMobile && (
            <div style={{ display: 'flex', background: 'rgba(0,0,0,0.4)', borderRadius: '20px', padding: '3px', border: '1px solid rgba(201, 162, 39, 0.3)' }}>
              <button onClick={() => setViewMode('mobile')} style={{ padding: '6px 14px', borderRadius: '18px', border: 'none', background: viewMode === 'mobile' ? '#c9a227' : 'transparent', color: viewMode === 'mobile' ? '#0f1419' : '#718096', cursor: 'pointer', fontSize: '11px', fontWeight: viewMode === 'mobile' ? '600' : '400' }}>📱 Mobile</button>
              <button onClick={() => setViewMode('desktop')} style={{ padding: '6px 14px', borderRadius: '18px', border: 'none', background: viewMode === 'desktop' ? '#c9a227' : 'transparent', color: viewMode === 'desktop' ? '#0f1419' : '#718096', cursor: 'pointer', fontSize: '11px', fontWeight: viewMode === 'desktop' ? '600' : '400' }}>🖥️ Desktop</button>
            </div>
          )}
          <div style={{ display: 'flex', gap: '8px' }}>
            <label style={{ background: 'rgba(201, 162, 39, 0.2)', border: '1px solid #c9a227', borderRadius: '4px', padding: '6px 12px', cursor: 'pointer', fontSize: '11px', display: 'flex', alignItems: 'center', gap: '4px' }}>
              📥 {!isMobile && 'Import'}
              <input type="file" accept=".xlsx,.xls" style={{ display: 'none' }} onChange={(e) => e.target.files[0] && handleFileImport(e.target.files[0])} />
            </label>
            <button onClick={handleExport} style={{ background: '#c9a227', color: '#0f1419', border: 'none', borderRadius: '4px', padding: '6px 12px', cursor: 'pointer', fontSize: '11px', fontWeight: 'bold' }}>📤 {!isMobile && 'Export'}</button>
          </div>
        </div>
      </header>

      {importStatus && (
        <div style={{ position: 'fixed', top: '70px', right: '10px', background: importStatus.success ? '#48bb78' : '#e53e3e', color: 'white', padding: '8px 16px', borderRadius: '4px', zIndex: 100, fontSize: '13px' }}>
          {importStatus.success ? '✓' : '✗'} {importStatus.message}
        </div>
      )}

      <nav style={{ background: 'rgba(26, 54, 93, 0.3)', padding: isMobile ? '5px 8px' : '6px 16px', display: 'flex', gap: '4px', borderBottom: '1px solid rgba(201, 162, 39, 0.2)', overflowX: 'auto', justifyContent: isMobile ? 'space-between' : 'flex-start' }}>
        {[
          { id: 'dashboard', icon: '📊', label: 'Dashboard' },
          { id: 'inputs', icon: '⚙️', label: 'Inputs' },
          { id: 'pl', icon: '💰', label: 'P&L' },
          { id: 'marketing', icon: '📣', label: 'Marketing' },
          { id: 'projection', icon: '📅', label: '12-Month' },
        ].map(tab => (
          <button key={tab.id} onClick={() => setActiveTab(tab.id)} title={tab.label}
            style={{ background: activeTab === tab.id ? '#c9a227' : 'transparent', color: activeTab === tab.id ? '#0f1419' : '#a0aec0', border: `1px solid ${activeTab === tab.id ? '#c9a227' : 'rgba(201, 162, 39, 0.3)'}`, borderRadius: '4px', padding: isMobile ? '6px 8px' : '5px 11px', cursor: 'pointer', fontSize: isMobile ? '14px' : '12px', whiteSpace: 'nowrap', flex: isMobile ? '1' : 'none', textAlign: 'center' }}>
            {isMobile ? tab.icon : `${tab.icon} ${tab.label}`}
          </button>
        ))}
      </nav>

      <main style={{ maxWidth: isMobile ? '100%' : '1200px', margin: '0 auto', padding: isMobile ? '12px' : '16px' }}>
        
        {activeTab === 'dashboard' && (
          <div>
            <div style={{ display: 'grid', gridTemplateColumns: isMobile ? 'repeat(2, 1fr)' : 'repeat(6, 1fr)', gap: isMobile ? '8px' : '12px', marginBottom: '16px' }}>
              {[
                { label: 'Revenue', value: fmt(calc.totalRevenue), color: '#3182ce' },
                { label: 'Net Profit', value: fmt(calc.netProfit), color: calc.netProfit >= 0 ? '#48bb78' : '#e53e3e' },
                { label: 'Customers', value: inputs.monthlyCustomers, color: '#c9a227' },
                { label: 'Avg Order', value: fmt(calc.avgOrderValue), color: '#805ad5' },
                { label: 'LTV', value: fmt(calc.customerLTV), color: '#38b2ac' },
                { label: 'LTV:CAC', value: calc.ltvCacRatio.toFixed(1) + 'x', color: calc.ltvCacRatio > 3 ? '#48bb78' : '#ed8936' },
              ].map((m, i) => (
                <div key={i} style={{ background: 'rgba(26, 54, 93, 0.3)', border: '1px solid rgba(201, 162, 39, 0.2)', borderRadius: '6px', padding: isMobile ? '10px' : '12px', textAlign: 'center' }}>
                  <p style={{ color: '#a0aec0', fontSize: isMobile ? '9px' : '10px', textTransform: 'uppercase', letterSpacing: '0.05em', margin: 0 }}>{m.label}</p>
                  <p style={{ color: m.color, fontSize: isMobile ? '16px' : '19px', fontWeight: '300', marginTop: '5px' }}>{m.value}</p>
                </div>
              ))}
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: isMobile ? '1fr' : '1fr 1fr', gap: '16px' }}>
              <div style={styles.card}>
                <h3 style={styles.cardTitle}>Revenue by Service</h3>
                <ResponsiveContainer width="100%" height={isMobile ? 180 : 200}>
                  <PieChart>
                    <Pie data={revenueBreakdown} cx="50%" cy="50%" innerRadius={isMobile ? 30 : 40} outerRadius={isMobile ? 60 : 70} paddingAngle={3} dataKey="value" label={({ name, percent }) => isMobile ? `${(percent * 100).toFixed(0)}%` : `${name}: ${(percent * 100).toFixed(0)}%`}>
                      {revenueBreakdown.map((entry, idx) => <Cell key={idx} fill={entry.color} />)}
                    </Pie>
                    <Tooltip formatter={(v) => fmt(v)} contentStyle={styles.tooltip} />
                    <Legend wrapperStyle={{ fontSize: isMobile ? '10px' : '12px' }} />
                  </PieChart>
                </ResponsiveContainer>
              </div>

              <div style={styles.card}>
                <h3 style={styles.cardTitle}>12-Month Projection</h3>
                <ResponsiveContainer width="100%" height={isMobile ? 180 : 200}>
                  <ComposedChart data={calc.monthlyProjection}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#2d3748" />
                    <XAxis dataKey="month" stroke="#a0aec0" tick={{ fontSize: isMobile ? 8 : 9 }} interval={isMobile ? 1 : 0} />
                    <YAxis tickFormatter={v => '$' + (v/1000) + 'k'} stroke="#a0aec0" tick={{ fontSize: isMobile ? 8 : 9 }} />
                    <Tooltip formatter={(v) => fmt(v)} contentStyle={styles.tooltip} />
                    <Area type="monotone" dataKey="revenue" fill="rgba(49, 130, 206, 0.3)" stroke="#3182ce" name="Revenue" />
                    <Line type="monotone" dataKey="profit" stroke="#48bb78" strokeWidth={2} dot={false} name="Profit" />
                  </ComposedChart>
                </ResponsiveContainer>
              </div>
            </div>

            <div style={styles.card}>
              <h3 style={styles.cardTitle}>Growth Scenarios</h3>
              <ResponsiveContainer width="100%" height={isMobile ? 160 : 180}>
                <BarChart data={scenarioData}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#2d3748" />
                  <XAxis dataKey="name" stroke="#a0aec0" tick={{ fontSize: isMobile ? 9 : 10 }} />
                  <YAxis tickFormatter={v => '$' + (v/1000) + 'k'} stroke="#a0aec0" tick={{ fontSize: isMobile ? 9 : 10 }} />
                  <Tooltip formatter={(v) => fmt(v)} contentStyle={styles.tooltip} />
                  <Bar dataKey="revenue" fill="#3182ce" name="Revenue" radius={[4, 4, 0, 0]} />
                  <Bar dataKey="profit" fill="#48bb78" name="Profit" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        )}

        {activeTab === 'inputs' && (
          <div>
            <p style={{ color: '#a0aec0', marginBottom: '16px', fontSize: '12px' }}>💡 Changes sync with Excel export. Drag & drop an Excel file to import.</p>
            <div style={{ display: 'grid', gridTemplateColumns: isMobile ? '1fr' : 'repeat(auto-fit, minmax(250px, 1fr))', gap: '16px' }}>
              <div style={styles.card}>
                <h3 style={styles.cardTitle}>Customer Volume</h3>
                <InputRow label="Monthly Customers" value={inputs.monthlyCustomers} onChange={v => updateInput('monthlyCustomers', v)} />
                <InputRow label="Alteration Mix %" value={inputs.alterationMix} onChange={v => updateInput('alterationMix', v)} />
                <InputRow label="Shirt Mix %" value={inputs.shirtMix} onChange={v => updateInput('shirtMix', v)} />
                <InputRow label="Suit Mix %" value={inputs.suitMix} onChange={v => updateInput('suitMix', v)} />
                <InputRow label="Other Mix %" value={inputs.otherMix} onChange={v => updateInput('otherMix', v)} />
                <p style={{ color: inputs.alterationMix + inputs.shirtMix + inputs.suitMix + inputs.otherMix === 100 ? '#48bb78' : '#e53e3e', fontSize: '11px', marginTop: '5px' }}>
                  Mix total: {inputs.alterationMix + inputs.shirtMix + inputs.suitMix + inputs.otherMix}%
                </p>
              </div>

              <div style={styles.card}>
                <h3 style={styles.cardTitle}>Pricing ($)</h3>
                <InputRow label="Avg Alteration" value={inputs.alterationPrice} onChange={v => updateInput('alterationPrice', v)} prefix="$" />
                <InputRow label="Avg Shirt" value={inputs.shirtPrice} onChange={v => updateInput('shirtPrice', v)} prefix="$" />
                <InputRow label="Avg Suit" value={inputs.suitPrice} onChange={v => updateInput('suitPrice', v)} prefix="$" />
                <InputRow label="Avg Other" value={inputs.otherPrice} onChange={v => updateInput('otherPrice', v)} prefix="$" />
              </div>

              <div style={styles.card}>
                <h3 style={styles.cardTitle}>Fixed Costs ($/mo)</h3>
                <InputRow label="Rent" value={inputs.rent} onChange={v => updateInput('rent', v)} prefix="$" />
                <InputRow label="Utilities" value={inputs.utilities} onChange={v => updateInput('utilities', v)} prefix="$" />
                <InputRow label="Insurance" value={inputs.insurance} onChange={v => updateInput('insurance', v)} prefix="$" />
                <InputRow label="Supplies" value={inputs.supplies} onChange={v => updateInput('supplies', v)} prefix="$" />
                <InputRow label="Owner Salary" value={inputs.ownerSalary} onChange={v => updateInput('ownerSalary', v)} prefix="$" />
              </div>

              <div style={styles.card}>
                <h3 style={styles.cardTitle}>Variable & Marketing</h3>
                <InputRow label="Fabric Cost %" value={inputs.fabricCostPct} onChange={v => updateInput('fabricCostPct', v)} suffix="%" />
                <InputRow label="Labor Cost %" value={inputs.laborCostPct} onChange={v => updateInput('laborCostPct', v)} suffix="%" />
                <InputRow label="Marketing $" value={inputs.marketingBudget} onChange={v => updateInput('marketingBudget', v)} prefix="$" />
                <InputRow label="CPC" value={inputs.costPerClick} onChange={v => updateInput('costPerClick', v)} prefix="$" step="0.1" />
                <InputRow label="Click→Lead %" value={inputs.clickToLeadPct} onChange={v => updateInput('clickToLeadPct', v)} suffix="%" />
                <InputRow label="Lead→Cust %" value={inputs.leadToCustomerPct} onChange={v => updateInput('leadToCustomerPct', v)} suffix="%" />
              </div>

              <div style={styles.card}>
                <h3 style={styles.cardTitle}>Customer Economics</h3>
                <InputRow label="Retention %" value={inputs.retentionPct} onChange={v => updateInput('retentionPct', v)} suffix="%" />
                <InputRow label="Referral %" value={inputs.referralPct} onChange={v => updateInput('referralPct', v)} suffix="%" />
                <InputRow label="Lifetime (yrs)" value={inputs.customerLifetime} onChange={v => updateInput('customerLifetime', v)} />
                <InputRow label="Visits/Year" value={inputs.visitsPerYear} onChange={v => updateInput('visitsPerYear', v)} />
              </div>
            </div>
          </div>
        )}

        {activeTab === 'pl' && (
          <div style={styles.card}>
            <h2 style={{ color: '#c9a227', margin: '0 0 16px', letterSpacing: '0.1em', fontSize: isMobile ? '14px' : '16px' }}>MONTHLY P&L</h2>
            
            <div style={{ marginBottom: '16px' }}>
              <h3 style={{ color: '#c9a227', fontSize: '12px', margin: '0 0 8px', background: 'rgba(201, 162, 39, 0.2)', padding: '6px' }}>REVENUE</h3>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: isMobile ? '12px' : '13px' }}>
                <thead><tr style={{ borderBottom: '1px solid #2d3748' }}><th style={styles.th}>Service</th><th style={styles.th}>Cust</th><th style={styles.th}>Price</th><th style={styles.th}>Revenue</th></tr></thead>
                <tbody>
                  <tr><td style={styles.td}>Alterations</td><td style={styles.tdNum}>{calc.alterationCustomers}</td><td style={styles.tdNum}>{fmt(inputs.alterationPrice)}</td><td style={styles.tdNum}>{fmt(calc.alterationRevenue)}</td></tr>
                  <tr><td style={styles.td}>Shirts</td><td style={styles.tdNum}>{calc.shirtCustomers}</td><td style={styles.tdNum}>{fmt(inputs.shirtPrice)}</td><td style={styles.tdNum}>{fmt(calc.shirtRevenue)}</td></tr>
                  <tr><td style={styles.td}>Suits</td><td style={styles.tdNum}>{calc.suitCustomers}</td><td style={styles.tdNum}>{fmt(inputs.suitPrice)}</td><td style={styles.tdNum}>{fmt(calc.suitRevenue)}</td></tr>
                  <tr><td style={styles.td}>Other</td><td style={styles.tdNum}>{calc.otherCustomers}</td><td style={styles.tdNum}>{fmt(inputs.otherPrice)}</td><td style={styles.tdNum}>{fmt(calc.otherRevenue)}</td></tr>
                  <tr style={{ fontWeight: 'bold', borderTop: '2px solid #c9a227' }}><td style={styles.td}>TOTAL</td><td style={styles.tdNum}>{inputs.monthlyCustomers}</td><td></td><td style={styles.tdNum}>{fmt(calc.totalRevenue)}</td></tr>
                </tbody>
              </table>
            </div>

            <div style={{ marginBottom: '16px' }}>
              <h3 style={{ color: '#c9a227', fontSize: '12px', margin: '0 0 8px', background: 'rgba(201, 162, 39, 0.2)', padding: '6px' }}>COGS</h3>
              <table style={{ width: '100%', fontSize: isMobile ? '12px' : '13px' }}>
                <tbody>
                  <tr><td style={styles.td}>Fabric/Materials</td><td style={styles.tdNum}>{fmt(calc.fabricCost)}</td></tr>
                  <tr><td style={styles.td}>Labor</td><td style={styles.tdNum}>{fmt(calc.laborCost)}</td></tr>
                  <tr style={{ fontWeight: 'bold' }}><td style={styles.td}>Total COGS</td><td style={styles.tdNum}>{fmt(calc.totalCOGS)}</td></tr>
                </tbody>
              </table>
            </div>

            <div style={{ background: 'rgba(72, 187, 120, 0.2)', padding: '10px', marginBottom: '16px', borderRadius: '4px', display: 'flex', justifyContent: 'space-between', fontSize: isMobile ? '13px' : '14px' }}>
              <span style={{ fontWeight: 'bold' }}>GROSS PROFIT</span>
              <span style={{ fontWeight: 'bold', color: '#48bb78' }}>{fmt(calc.grossProfit)} ({fmtPct(calc.grossMargin)})</span>
            </div>

            <div style={{ marginBottom: '16px' }}>
              <h3 style={{ color: '#c9a227', fontSize: '12px', margin: '0 0 8px', background: 'rgba(201, 162, 39, 0.2)', padding: '6px' }}>OPEX</h3>
              <table style={{ width: '100%', fontSize: isMobile ? '12px' : '13px' }}>
                <tbody>
                  <tr><td style={styles.td}>Rent</td><td style={styles.tdNum}>{fmt(inputs.rent)}</td></tr>
                  <tr><td style={styles.td}>Utilities</td><td style={styles.tdNum}>{fmt(inputs.utilities)}</td></tr>
                  <tr><td style={styles.td}>Insurance</td><td style={styles.tdNum}>{fmt(inputs.insurance)}</td></tr>
                  <tr><td style={styles.td}>Supplies</td><td style={styles.tdNum}>{fmt(inputs.supplies)}</td></tr>
                  <tr><td style={styles.td}>Salary</td><td style={styles.tdNum}>{fmt(inputs.ownerSalary)}</td></tr>
                  <tr><td style={styles.td}>Marketing</td><td style={styles.tdNum}>{fmt(inputs.marketingBudget)}</td></tr>
                  <tr style={{ fontWeight: 'bold' }}><td style={styles.td}>Total OpEx</td><td style={styles.tdNum}>{fmt(calc.totalOpEx)}</td></tr>
                </tbody>
              </table>
            </div>

            <div style={{ background: calc.netProfit >= 0 ? 'rgba(72, 187, 120, 0.3)' : 'rgba(229, 62, 62, 0.3)', padding: '12px', borderRadius: '6px', display: 'flex', justifyContent: 'space-between', fontSize: isMobile ? '14px' : '16px' }}>
              <span style={{ fontWeight: 'bold' }}>NET PROFIT</span>
              <span style={{ fontWeight: 'bold', color: calc.netProfit >= 0 ? '#48bb78' : '#e53e3e' }}>{fmt(calc.netProfit)} ({fmtPct(calc.netMargin)})</span>
            </div>
          </div>
        )}

        {activeTab === 'marketing' && (
          <div style={{ display: 'grid', gridTemplateColumns: isMobile ? '1fr' : 'repeat(3, 1fr)', gap: '16px' }}>
            <div style={styles.card}>
              <h3 style={styles.cardTitle}>Marketing Funnel</h3>
              <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                {[
                  { label: 'Ad Spend', value: fmt(inputs.marketingBudget), width: '100%', color: '#1a365d' },
                  { label: 'Clicks', value: Math.round(calc.clicks), width: '75%', color: '#2c5282' },
                  { label: 'Leads', value: calc.leads.toFixed(1), width: '40%', color: '#3182ce' },
                  { label: 'Customers', value: calc.newCustomers.toFixed(1), width: '20%', color: '#c9a227' },
                ].map((s, i) => (
                  <div key={i} style={{ width: s.width, margin: '0 auto', background: s.color, padding: isMobile ? '6px' : '8px', borderRadius: '4px', textAlign: 'center' }}>
                    <div style={{ fontWeight: 'bold', fontSize: isMobile ? '14px' : '15px' }}>{s.value}</div>
                    <div style={{ fontSize: '10px', opacity: 0.8 }}>{s.label}</div>
                  </div>
                ))}
              </div>
              <div style={{ marginTop: '12px', padding: '8px', background: 'rgba(201, 162, 39, 0.1)', borderRadius: '4px', display: 'flex', justifyContent: 'space-between', fontSize: '13px' }}>
                <span>CPA:</span><span style={{ fontWeight: 'bold', color: '#c9a227' }}>{fmt(calc.cpa)}</span>
              </div>
            </div>

            <div style={styles.card}>
              <h3 style={styles.cardTitle}>Customer LTV</h3>
              <table style={{ width: '100%', fontSize: isMobile ? '12px' : '13px' }}>
                <tbody>
                  <tr><td style={styles.td}>Avg Order</td><td style={styles.tdNum}>{fmt(calc.avgOrderValue)}</td></tr>
                  <tr><td style={styles.td}>× Visits/Yr</td><td style={styles.tdNum}>{inputs.visitsPerYear}</td></tr>
                  <tr><td style={styles.td}>= Annual Rev</td><td style={styles.tdNum}>{fmt(calc.annualRevenuePerCustomer)}</td></tr>
                  <tr><td style={styles.td}>× Lifetime</td><td style={styles.tdNum}>{inputs.customerLifetime} yrs</td></tr>
                  <tr><td style={styles.td}>× Retention</td><td style={styles.tdNum}>{inputs.retentionPct}%</td></tr>
                  <tr style={{ fontWeight: 'bold', borderTop: '2px solid #c9a227' }}><td style={styles.td}>= LTV</td><td style={{ ...styles.tdNum, color: '#48bb78', fontSize: isMobile ? '14px' : '16px' }}>{fmt(calc.customerLTV)}</td></tr>
                </tbody>
              </table>
            </div>

            <div style={styles.card}>
              <h3 style={styles.cardTitle}>Key Ratios</h3>
              <div style={{ background: calc.ltvCacRatio > 3 ? 'rgba(72, 187, 120, 0.2)' : 'rgba(237, 137, 54, 0.2)', padding: '12px', borderRadius: '6px', marginBottom: '12px' }}>
                <div style={{ fontSize: '10px', color: '#a0aec0' }}>LTV:CAC Ratio</div>
                <div style={{ fontSize: isMobile ? '21px' : '24px', fontWeight: 'bold', color: calc.ltvCacRatio > 3 ? '#48bb78' : '#ed8936' }}>{calc.ltvCacRatio.toFixed(1)}x</div>
                <div style={{ fontSize: '10px', color: '#a0aec0' }}>{calc.ltvCacRatio > 3 ? '✓ Healthy' : '⚠️ Below 3x target'}</div>
              </div>
              <div style={{ background: 'rgba(26, 54, 93, 0.3)', padding: '12px', borderRadius: '6px' }}>
                <div style={{ fontSize: '10px', color: '#a0aec0' }}>Months to Payback</div>
                <div style={{ fontSize: isMobile ? '16px' : '19px', fontWeight: 'bold' }}>{calc.monthsToPayback.toFixed(1)}</div>
              </div>
            </div>
          </div>
        )}

        {activeTab === 'projection' && (
          <div style={styles.card}>
            <h3 style={styles.cardTitle}>12-Month Projection</h3>
            <p style={{ color: '#a0aec0', fontSize: '11px', marginBottom: '12px' }}>Adjust seasonality factors below</p>
            
            {isMobile ? (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                {calc.monthlyProjection.map((m, i) => (
                  <div key={i} style={{ background: 'rgba(26, 54, 93, 0.3)', borderRadius: '6px', padding: '10px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <div>
                      <div style={{ fontWeight: 'bold', color: '#c9a227' }}>{m.month}</div>
                      <div style={{ fontSize: '11px', color: '#a0aec0' }}>{m.customers} cust</div>
                    </div>
                    <div style={{ textAlign: 'center' }}>
                      <input type="number" value={seasonality[i]} step="0.05" onChange={(e) => updateSeasonality(i, e.target.value)} style={{ width: '50px', background: 'rgba(45, 55, 72, 0.5)', border: '1px solid rgba(201, 162, 39, 0.3)', borderRadius: '3px', padding: '3px', color: '#c9a227', fontSize: '12px', textAlign: 'center' }} />
                      <div style={{ fontSize: '9px', color: '#718096' }}>season</div>
                    </div>
                    <div style={{ textAlign: 'right' }}>
                      <div style={{ fontSize: '14px' }}>{fmt(m.revenue)}</div>
                      <div style={{ fontSize: '12px', color: m.profit >= 0 ? '#48bb78' : '#e53e3e' }}>{fmt(m.profit)}</div>
                    </div>
                  </div>
                ))}
                <div style={{ background: 'rgba(201, 162, 39, 0.2)', borderRadius: '6px', padding: '12px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginTop: '8px' }}>
                  <div style={{ fontWeight: 'bold', color: '#c9a227' }}>ANNUAL</div>
                  <div style={{ textAlign: 'right' }}>
                    <div style={{ fontSize: '16px', fontWeight: 'bold' }}>{fmt(calc.annualRevenue)}</div>
                    <div style={{ fontSize: '14px', fontWeight: 'bold', color: calc.annualProfit >= 0 ? '#48bb78' : '#e53e3e' }}>{fmt(calc.annualProfit)}</div>
                  </div>
                </div>
              </div>
            ) : (
              <div style={{ overflowX: 'auto' }}>
                <table style={{ width: '100%', minWidth: '800px', borderCollapse: 'collapse', fontSize: '12px' }}>
                  <thead>
                    <tr style={{ borderBottom: '2px solid #c9a227' }}>
                      <th style={styles.th}>Metric</th>
                      {calc.monthlyProjection.map((m, i) => <th key={i} style={{ ...styles.th, width: '55px' }}>{m.month}</th>)}
                      <th style={{ ...styles.th, background: 'rgba(201, 162, 39, 0.3)' }}>TOTAL</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td style={styles.td}>Season</td>
                      {seasonality.map((s, i) => (
                        <td key={i} style={{ padding: '3px' }}>
                          <input type="number" value={s} step="0.05" onChange={(e) => updateSeasonality(i, e.target.value)} style={{ width: '40px', background: 'rgba(45, 55, 72, 0.5)', border: '1px solid rgba(201, 162, 39, 0.3)', borderRadius: '3px', padding: '3px', color: '#c9a227', fontSize: '11px', textAlign: 'center' }} />
                        </td>
                      ))}
                      <td style={styles.tdNum}>-</td>
                    </tr>
                    <tr><td style={styles.td}>Cust</td>{calc.monthlyProjection.map((m, i) => <td key={i} style={styles.tdNum}>{m.customers}</td>)}<td style={{ ...styles.tdNum, fontWeight: 'bold' }}>{calc.monthlyProjection.reduce((s, m) => s + m.customers, 0)}</td></tr>
                    <tr style={{ fontWeight: 'bold' }}><td style={styles.td}>Rev</td>{calc.monthlyProjection.map((m, i) => <td key={i} style={styles.tdNum}>{fmt(m.revenue)}</td>)}<td style={styles.tdNum}>{fmt(calc.annualRevenue)}</td></tr>
                    <tr><td style={styles.td}>Costs</td>{calc.monthlyProjection.map((m, i) => <td key={i} style={styles.tdNum}>{fmt(m.totalCosts)}</td>)}<td style={styles.tdNum}>{fmt(calc.annualCosts)}</td></tr>
                    <tr style={{ borderTop: '2px solid #c9a227' }}>
                      <td style={{ ...styles.td, fontWeight: 'bold' }}>Profit</td>
                      {calc.monthlyProjection.map((m, i) => <td key={i} style={{ ...styles.tdNum, fontWeight: 'bold', color: m.profit >= 0 ? '#48bb78' : '#e53e3e' }}>{fmt(m.profit)}</td>)}
                      <td style={{ ...styles.tdNum, fontWeight: 'bold', color: calc.annualProfit >= 0 ? '#48bb78' : '#e53e3e' }}>{fmt(calc.annualProfit)}</td>
                    </tr>
                  </tbody>
                </table>
              </div>
            )}

            <div style={{ marginTop: '24px' }}>
              <ResponsiveContainer width="100%" height={isMobile ? 200 : 250}>
                <ComposedChart data={calc.monthlyProjection}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#2d3748" />
                  <XAxis dataKey="month" stroke="#a0aec0" tick={{ fontSize: isMobile ? 8 : 10 }} interval={isMobile ? 1 : 0} />
                  <YAxis tickFormatter={v => '$' + (v/1000) + 'k'} stroke="#a0aec0" tick={{ fontSize: isMobile ? 8 : 10 }} />
                  <Tooltip formatter={(v) => fmt(v)} contentStyle={styles.tooltip} />
                  <Legend wrapperStyle={{ fontSize: isMobile ? '10px' : '12px' }} />
                  <Area type="monotone" dataKey="revenue" fill="rgba(49, 130, 206, 0.3)" stroke="#3182ce" name="Revenue" />
                  <Area type="monotone" dataKey="totalCosts" fill="rgba(229, 62, 62, 0.2)" stroke="#e53e3e" name="Costs" />
                  <Line type="monotone" dataKey="profit" stroke="#48bb78" strokeWidth={3} name="Profit" />
                </ComposedChart>
              </ResponsiveContainer>
            </div>
          </div>
        )}
      </main>

      <footer style={{ background: '#1a365d', borderTop: '2px solid #c9a227', padding: '12px', textAlign: 'center', color: '#718096', fontSize: '10px' }}>
        Michael Iji Custom Design & Tailoring • Cary, NC • 📊 Excel Sync
      </footer>
    </div>
  )
}
