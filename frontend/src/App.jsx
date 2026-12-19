import { useCallback, useEffect, useRef, useState } from 'react'
import './App.css'
import './backend-status.css'

const API = import.meta.env.VITE_API_URL || 'https://ajaia-backend-ca24.onrender.com/api'
const BACKEND_PING_URL = import.meta.env.VITE_BACKEND_PING_URL || `${API.replace(/\/$/, '')}/health`
const dateLabel = (value) => value ? new Intl.DateTimeFormat('en', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }).format(new Date(value)) : 'Just now'
const initials = (value) => (value || '?').slice(0, 1).toUpperCase()
const emptyCells = {}
const xmlEscape = (value) => String(value).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;').replaceAll("'", '&apos;')
const parseXml = (source) => new DOMParser().parseFromString(source, 'application/xml')
const xmlNodes = (root, name) => [...root.getElementsByTagNameNS('*', name)]

function workbookToXlsxXml(workbook) {
  const fonts = [{ bold: false, color: 'FF23362B' }]
  const fills = ['none', 'gray125']
  const styleIds = new Map([[JSON.stringify({}), 0]])
  const styles = [{ font: 0, fill: 0 }]
  const getStyleId = (style = {}) => {
    const key = JSON.stringify(style)
    if (styleIds.has(key)) return styleIds.get(key)
    const font = { bold: Boolean(style.bold), color: `FF${(style.color || '#23362b').replace('#', '')}` }
    let fontId = fonts.findIndex((item) => item.bold === font.bold && item.color === font.color)
    if (fontId < 0) { fontId = fonts.push(font) - 1 }
    let fillId = 0
    if (style.background) { const fill = `FF${style.background.replace('#', '')}`; fillId = fills.indexOf(fill); if (fillId < 0) fillId = fills.push(fill) - 1; fillId += 2 }
    const id = styles.push({ font: fontId, fill: fillId }) - 1; styleIds.set(key, id); return id
  }
  const worksheetXml = (sheet) => {
    const rows = new Map()
    for (const [address, raw] of Object.entries(sheet.cells || {})) {
      const match = address.match(/^([A-Z]+)(\d+)$/i); if (!match) continue
      const rowNumber = Number(match[2]); if (!rows.has(rowNumber)) rows.set(rowNumber, [])
      const value = String(raw ?? '')
      const styleId = getStyleId(sheet.styles?.[address])
      const styleAttribute = styleId ? ` s="${styleId}"` : ''
      const xmlValue = value.startsWith('=') ? `<f>${xmlEscape(value.slice(1))}</f><v></v>` : value !== '' && Number.isFinite(Number(value)) ? `<v>${Number(value)}</v>` : `<is><t xml:space="preserve">${xmlEscape(value)}</t></is>`
      const type = value.startsWith('=') || (value !== '' && Number.isFinite(Number(value))) ? '' : ' t="inlineStr"'
      rows.get(rowNumber).push(`<c r="${address.toUpperCase()}"${type}${styleAttribute}>${xmlValue}</c>`)
    }
    const data = [...rows].sort(([a], [b]) => a - b).map(([row, cells]) => `<row r="${row}">${cells.join('')}</row>`).join('')
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData>${data}</sheetData></worksheet>`
  }
  const fontXml = fonts.map((font) => `<font>${font.bold ? '<b/>' : ''}<sz val="11"/><color rgb="${font.color}"/><name val="Calibri"/></font>`).join('')
  const fillXml = `<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fills.slice(2).map((color) => `<fill><patternFill patternType="solid"><fgColor rgb="${color}"/><bgColor indexed="64"/></patternFill></fill>`).join('')}`
  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="${fonts.length}">${fontXml}</fonts><fills count="${fills.length}">${fillXml}</fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${styles.length}">${styles.map((style) => `<xf numFmtId="0" fontId="${style.font}" fillId="${style.fill}" borderId="0" xfId="0" applyFont="1" applyFill="1"/>`).join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`
  const sheets = workbook.sheets.length ? workbook.sheets : [{ name: 'Sheet 1', cells: {} }]
  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheets.map((sheet, index) => `<sheet name="${xmlEscape(sheet.name.slice(0, 31))}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`).join('')}</sheets><calcPr calcId="191029" calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>`
  const relationships = sheets.map((_, index) => `<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`).join('') + `<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`
  const contentTypes = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((_, index) => `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`
  const files = { '[Content_Types].xml': contentTypes, '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`, 'xl/workbook.xml': workbookXml, 'xl/_rels/workbook.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships}</Relationships>`, 'xl/styles.xml': stylesXml }
  sheets.forEach((sheet, index) => { files[`xl/worksheets/sheet${index + 1}.xml`] = worksheetXml(sheet) })
  return files
}

async function parseXlsxFile(file) {
  const { unzipSync, strFromU8 } = await import('fflate')
  if (!file.name.toLowerCase().endsWith('.xlsx')) throw new Error('Choose an .xlsx workbook. Older .xls files are not supported.')
  if (file.size > 10 * 1024 * 1024) throw new Error('Workbook must be smaller than 10 MB')
  const bytes = new Uint8Array(await file.arrayBuffer())
  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new Error('This file is not a valid .xlsx workbook. Choose an unencrypted Excel workbook.')
  let archive
  try { archive = unzipSync(bytes) } catch { throw new Error('Could not read this workbook. Check that it is a valid, unencrypted .xlsx file and try saving it again from Excel.') }
  const read = (path) => archive[path] ? strFromU8(archive[path]) : ''
  if (!read('xl/workbook.xml')) throw new Error('This ZIP file does not contain an Excel workbook.')
  const workbookXml = parseXml(read('xl/workbook.xml'))
  const relationshipsXml = parseXml(read('xl/_rels/workbook.xml.rels'))
  const relTargets = new Map(xmlNodes(relationshipsXml, 'Relationship').map((node) => [node.getAttribute('Id'), node.getAttribute('Target')]))
  const stringsXml = parseXml(read('xl/sharedStrings.xml'))
  const strings = xmlNodes(stringsXml, 'si').map((node) => xmlNodes(node, 't').map((part) => part.textContent).join(''))
  const stylesXml = parseXml(read('xl/styles.xml'))
  const fonts = xmlNodes(stylesXml, 'fonts')[0] ? xmlNodes(stylesXml, 'fonts')[0].children : []
  const fills = xmlNodes(stylesXml, 'fills')[0] ? xmlNodes(stylesXml, 'fills')[0].children : []
  const xfs = xmlNodes(stylesXml, 'cellXfs')[0] ? xmlNodes(stylesXml, 'cellXfs')[0].children : []
  const sheetNodes = xmlNodes(workbookXml, 'sheet')
  const sheets = sheetNodes.map((sheetNode) => {
    const target = relTargets.get(sheetNode.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id')) || relTargets.get(sheetNode.getAttribute('r:id'))
    const path = target?.startsWith('/') ? target.slice(1) : target?.startsWith('xl/') ? target : `xl/${target}`
    const xml = parseXml(read(path))
    const cells = {}; const cellStyles = {}
    for (const node of xmlNodes(xml, 'c')) {
      const address = node.getAttribute('r'); const type = node.getAttribute('t')
      const formula = xmlNodes(node, 'f')[0]?.textContent
      const valueNode = xmlNodes(node, 'v')[0]
      const inline = xmlNodes(node, 't').map((part) => part.textContent).join('')
      const value = formula ? `=${formula}` : type === 's' ? strings[Number(valueNode?.textContent)] ?? '' : type === 'inlineStr' ? inline : type === 'b' ? valueNode?.textContent === '1' ? 'TRUE' : 'FALSE' : valueNode?.textContent ?? ''
      if (value !== '') cells[address] = value
      const xf = xfs[Number(node.getAttribute('s') || 0)]
      if (xf) {
        const font = fonts[Number(xf.getAttribute('fontId') || 0)]; const fill = fills[Number(xf.getAttribute('fillId') || 0)]
        const rgb = xmlNodes(font || document.createElement('div'), 'color')[0]?.getAttribute('rgb')?.slice(-6)
        const fillRgb = xmlNodes(fill || document.createElement('div'), 'fgColor')[0]?.getAttribute('rgb')?.slice(-6)
        const bold = xmlNodes(font || document.createElement('div'), 'b').length > 0
        if (rgb || fillRgb || bold) cellStyles[address] = { ...(rgb ? { color: `#${rgb}` } : {}), ...(fillRgb ? { background: `#${fillRgb}` } : {}), ...(bold ? { bold: true } : {}) }
      }
    }
    return { name: sheetNode.getAttribute('name') || `Sheet ${sheets.length + 1}`, cells, styles: cellStyles }
  })
  if (!sheets.length) throw new Error('No worksheets found in that file')
  return { kind: 'spreadsheet', version: 1, sheets }
}
const newWorkbook = () => ({ kind: 'spreadsheet', version: 1, sheets: [{ name: 'Sheet 1', cells: {} }] })
const workbookFrom = (content) => {
  try { const parsed = JSON.parse(content || ''); return parsed.kind === 'spreadsheet' && Array.isArray(parsed.sheets) ? parsed : null } catch { return null }
}
const columnName = (index) => { let name = ''; for (let n = index + 1; n; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + ((n - 1) % 26)) + name; return name }
const columnIndex = (name) => [...name].reduce((total, char) => total * 26 + char.charCodeAt(0) - 64, 0) - 1

function formulaValue(raw, cells, trail = new Set()) {
  if (raw == null || raw === '') return ''
  if (typeof raw !== 'string' || !raw.startsWith('=')) return raw
  const formula = raw.slice(1).trim().toUpperCase()
  const ranges = [...formula.matchAll(/(SUM|AVERAGE|MIN|MAX|COUNT)\(([A-Z]+\d+):([A-Z]+\d+)\)/g)]
  let expression = formula
  for (const match of ranges) {
    const [, fn, first, last] = match
    const a = first.match(/^([A-Z]+)(\d+)$/); const b = last.match(/^([A-Z]+)(\d+)$/)
    const values = []
    if (a && b) for (let row = Math.min(+a[2], +b[2]); row <= Math.max(+a[2], +b[2]); row++) for (let col = Math.min(columnIndex(a[1]), columnIndex(b[1])); col <= Math.max(columnIndex(a[1]), columnIndex(b[1])); col++) values.push(Number(formulaValue(cells[`${columnName(col)}${row}`], cells, trail)) || 0)
    const result = fn === 'SUM' ? values.reduce((sum, value) => sum + value, 0) : fn === 'AVERAGE' ? values.reduce((sum, value) => sum + value, 0) / (values.length || 1) : fn === 'MIN' ? Math.min(...values) : fn === 'MAX' ? Math.max(...values) : values.length
    expression = expression.replace(match[0], String(Number.isFinite(result) ? result : 0))
  }
  expression = expression.replace(/([A-Z]+\d+)/g, (_ref, address) => {
    if (trail.has(address)) return '0'
    const next = new Set(trail); next.add(address)
    const value = formulaValue(cells[address], cells, next)
    return String(Number(value) || 0)
  })
  if (!/^[\d+\-*/().\s]+$/.test(expression)) return '#ERROR!'
  try {
    const tokens = expression.match(/\d+(?:\.\d+)?|[()+\-*/]/g) || []
    let cursor = 0
    const factor = () => { const token = tokens[cursor++]; if (token === '(') { const value = sum(); cursor++; return value } if (token === '-') return -factor(); if (token === '+') return factor(); return Number(token) }
    const product = () => { let value = factor(); while (tokens[cursor] === '*' || tokens[cursor] === '/') { const op = tokens[cursor++]; const next = factor(); value = op === '*' ? value * next : next === 0 ? NaN : value / next } return value }
    const sum = () => { let value = product(); while (tokens[cursor] === '+' || tokens[cursor] === '-') { const op = tokens[cursor++]; const next = product(); value = op === '+' ? value + next : value - next } return value }
    const result = sum(); return Number.isFinite(result) ? result : '#ERROR!'
  } catch { return '#ERROR!' }
}

async function api(path, token, options = {}) {
  const response = await fetch(`${API}${path}`, {
    ...options,
    headers: { 'Content-Type': 'application/json', ...(token ? { Authorization: `Bearer ${token}` } : {}), ...options.headers },
  })
  if (!response.ok) {
    const body = await response.json().catch(() => ({}))
    throw new Error(body.detail || body.message || 'Something went wrong. Please try again.')
  }
  return response.status === 204 ? null : response.json()
}

function App() {
  const [session, setSession] = useState(() => { try { return JSON.parse(localStorage.getItem('ajaia-session') || 'null') } catch { return null } })
  const user = session?.email || ''
  const [docs, setDocs] = useState([])
  const [active, setActive] = useState(null)
  const [query, setQuery] = useState('')
  const [notice, setNotice] = useState('')
  const [backendStatus, setBackendStatus] = useState('checking')
  const [loading, setLoading] = useState(Boolean(session))
  const [busy, setBusy] = useState(false)
  const [shareOpen, setShareOpen] = useState(false)
  const [email, setEmail] = useState('')
  const [suggestions, setSuggestions] = useState([])
  const [selectedInvite, setSelectedInvite] = useState(null)
  const [deleteOpen, setDeleteOpen] = useState(false)
  const [tableOpen, setTableOpen] = useState(false)
  const [tableRows, setTableRows] = useState('3')
  const [tableColumns, setTableColumns] = useState('3')
  const [filter, setFilter] = useState('all')
  const [createOpen, setCreateOpen] = useState(false)
  const [newTitle, setNewTitle] = useState('')
  const [newKind, setNewKind] = useState('document')
  const [adminOpen, setAdminOpen] = useState(false)
  const [adminUsers, setAdminUsers] = useState([])
  const [adminDocs, setAdminDocs] = useState([])
  const [adminLoading, setAdminLoading] = useState(() => session?.role === 'ADMIN')
  const [adminError, setAdminError] = useState('')
  const fileRef = useRef(null)
  const editorRef = useRef(null)
  const timer = useRef(null)
  const pendingContent = useRef('')
  const selectionRange = useRef(null)
  const activeId = active?.id
  const activeContent = active?.content

  useEffect(() => {
    let timerId
    let stopped = false
    let controller
    const ping = async () => {
      controller = new AbortController()
      const timeoutId = window.setTimeout(() => controller.abort(), 12000)
      try {
        const response = await fetch(BACKEND_PING_URL, { method: 'GET', cache: 'no-store', signal: controller.signal })
        if (!response.ok) throw new Error(`Health check returned ${response.status}`)
        setBackendStatus('online')
      } catch {
        setBackendStatus('offline')
      } finally {
        window.clearTimeout(timeoutId)
        if (!stopped) {
          const nextDelay = (8 + Math.random() * 4) * 60 * 1000
          timerId = window.setTimeout(ping, nextDelay)
        }
      }
    }
    ping()
    return () => {
      stopped = true
      window.clearTimeout(timerId)
      controller?.abort()
    }
  }, [])

  const refresh = useCallback(async (preferredId) => {
    if (!session) return
    try {
      const all = await api('/documents', session.token)
      setDocs(all)
      if (preferredId) setActive(all.find((document) => document.id === preferredId) || null)
    } catch (error) { setNotice(error.message) }
    finally { setLoading(false) }
  }, [session])

  useEffect(() => {
    if (!session?.token || session.role === 'ADMIN') return undefined
    let mounted = true
    api('/documents', session.token).then((all) => {
      if (!mounted) return
      setDocs(all)
      setActive(null)
    }).catch((error) => { if (mounted) setNotice(error.message) })
      .finally(() => { if (mounted) setLoading(false) })
    return () => { mounted = false }
  }, [session?.token, session?.role])

  useEffect(() => {
    if (session?.role !== 'ADMIN') return undefined
    let mounted = true
    Promise.all([api('/admin/users', session.token), api('/admin/documents', session.token)])
      .then(([users, documents]) => { if (mounted) { setAdminUsers(users); setAdminDocs(documents); setAdminError('') } })
      .catch((error) => { if (mounted) setAdminError(error.message) })
      .finally(() => { if (mounted) setAdminLoading(false) })
    return () => { mounted = false }
  }, [session?.token, session?.role])

  useEffect(() => {
    if (activeId && editorRef.current && editorRef.current.innerHTML !== activeContent) editorRef.current.innerHTML = activeContent || ''
  }, [activeId, activeContent])
  useEffect(() => () => clearTimeout(timer.current), [])

  useEffect(() => {
    if (!shareOpen || email.trim().length < 2 || !session?.token) return undefined
    let mounted = true
    const timeout = setTimeout(() => api(`/users/search?q=${encodeURIComponent(email.trim())}`, session.token)
      .then((users) => { if (mounted) setSuggestions(users) })
      .catch(() => { if (mounted) setSuggestions([]) }), 220)
    return () => { mounted = false; clearTimeout(timeout) }
  }, [email, shareOpen, session])

  const saveContent = useCallback(async (id, content) => {
    if (!id || !session?.token) return
    try {
      const saved = await api(`/documents/${id}`, session.token, { method: 'PUT', body: JSON.stringify({ content }) })
      setDocs((previous) => previous.map((document) => document.id === saved.id ? { ...document, ...saved } : document))
      setActive((previous) => previous?.id === saved.id ? { ...previous, ...saved } : previous)
      setNotice('All changes saved')
    } catch (error) { setNotice(error.message) }
  }, [session])
  const activeIdRef = useRef(active?.id)
  useEffect(() => { activeIdRef.current = active?.id }, [active?.id])
  const saveSpreadsheet = useCallback((content) => { if (activeIdRef.current) saveContent(activeIdRef.current, content) }, [saveContent])

  const edit = (event) => {
    pendingContent.current = event.currentTarget.innerHTML
    setNotice('Saving...')
    clearTimeout(timer.current)
    timer.current = setTimeout(() => saveContent(active?.id, pendingContent.current), 650)
  }

  const create = async (title, content = '') => {
    const cleanTitle = title.trim()
    if (!cleanTitle) { setNotice('Enter a title for your document'); return }
    setBusy(true)
    try {
      const document = await api('/documents', session.token, { method: 'POST', body: JSON.stringify({ title: cleanTitle, content }) })
      setCreateOpen(false)
      setNewTitle('')
      await refresh(document.id)
      setNotice('Document created')
    } catch (error) { setNotice(error.message) }
    finally { setBusy(false) }
  }

  const rename = async (event) => {
    const title = event.currentTarget.value.trim()
    const original = docs.find((document) => document.id === active?.id)?.title
    if (!title || title === original) {
      if (!title) setActive((previous) => previous ? { ...previous, title: original } : previous)
      return
    }
    try {
      const saved = await api(`/documents/${active.id}`, session.token, { method: 'PUT', body: JSON.stringify({ title }) })
      setActive((previous) => previous?.id === saved.id ? { ...previous, ...saved } : previous)
      setDocs((previous) => previous.map((document) => document.id === saved.id ? { ...document, ...saved } : document))
      setNotice('Name updated')
    } catch (error) { setNotice(error.message) }
  }

  const share = async (event) => {
    event.preventDefault()
    if (!selectedInvite || selectedInvite.email.toLowerCase() !== email.trim().toLowerCase()) { setNotice('Select a registered user from the suggestions'); return }
    try {
      const saved = await api(`/documents/${active.id}/share`, session.token, { method: 'POST', body: JSON.stringify({ email: selectedInvite.email }) })
      setActive((previous) => previous?.id === saved.id ? { ...previous, ...saved } : previous)
      setDocs((previous) => previous.map((document) => document.id === saved.id ? { ...document, ...saved } : document))
      setEmail('')
      setSelectedInvite(null)
      setSuggestions([])
      setNotice('Access granted')
    } catch (error) { setNotice(error.message) }
  }

  const deleteDocument = async () => {
    if (!active || !canManage) return
    try {
      await api(`/documents/${active.id}`, session.token, { method: 'DELETE' })
      setDocs((previous) => previous.filter((document) => document.id !== active.id))
      setActive(null)
      setDeleteOpen(false)
      setNotice('Document deleted')
    } catch (error) { setDeleteOpen(false); setNotice(error.message) }
  }

  const applyEditorCommand = (command, value = null) => {
    const selection = window.getSelection()
    if (selectionRange.current && selection) {
      selection.removeAllRanges()
      selection.addRange(selectionRange.current)
    }
    editorRef.current?.focus()
    document.execCommand(command, false, value)
    edit({ currentTarget: editorRef.current })
  }

  const insertTable = () => {
    setTableRows('3')
    setTableColumns('3')
    setTableOpen(true)
  }

  const confirmInsertTable = (event) => {
    event.preventDefault()
    const rows = Number(tableRows)
    const columns = Number(tableColumns)
    if (!Number.isInteger(rows) || rows < 1 || rows > 12 || !Number.isInteger(columns) || columns < 1 || columns > 8) {
      setNotice('Table size must be 1–12 rows and 1–8 columns')
      return
    }
    const table = `<table><tbody>${Array.from({ length: rows }, (_, row) => `<tr>${Array.from({ length: columns }, (_, column) => row === 0 ? `<th>Header ${column + 1}</th>` : '<td><br></td>').join('')}</tr>`).join('')}</tbody></table><p><br></p>`
    applyEditorCommand('insertHTML', table)
    setTableOpen(false)
  }

  const importFile = async (event) => {
    const file = event.target.files?.[0]
    if (!file) return
    if (!/\.(txt|md)$/i.test(file.name)) { setNotice('Choose a .txt or .md file'); event.target.value = ''; return }
    if (file.size > 1024 * 1024) { setNotice('Files must be smaller than 1 MB'); event.target.value = ''; return }
    try {
      const text = await file.text()
      const content = text.split(/\r?\n/).map((line) => line ? `<p>${escapeHtml(line)}</p>` : '<p><br></p>').join('')
      await create(file.name.replace(/\.(txt|md)$/i, ''), content)
    } catch { setNotice('Could not read that file') }
    event.target.value = ''
  }

  const openAdmin = async () => {
    try {
      const [users, documents] = await Promise.all([api('/admin/users', session.token), api('/admin/documents', session.token)])
      setAdminUsers(users)
      setAdminDocs(documents)
      setAdminOpen(true)
    } catch (error) { setNotice(error.message) }
  }

  const logout = () => {
    localStorage.removeItem('ajaia-session')
    setSession(null); setDocs([]); setActive(null); setAdminOpen(false); setNotice('Signed out')
  }

  if (!session) return <AuthPage onAuthenticated={(value) => { localStorage.setItem('ajaia-session', JSON.stringify(value)); setSession(value); setLoading(true); setAdminLoading(value.role === 'ADMIN') }} />
  if (session.role === 'ADMIN') return <AdminDashboard users={adminUsers} documents={adminDocs} loading={adminLoading} error={adminError} onLogout={logout} />

  const listed = docs.filter((document) => (filter === 'all' || (filter === 'owned' ? document.owner.toLowerCase() === user : document.owner.toLowerCase() !== user)) && `${document.title} ${document.owner}`.toLowerCase().includes(query.toLowerCase()))
  const owned = docs.filter((document) => document.owner.toLowerCase() === user).length
  const shared = docs.length - owned
  const canManage = active?.owner.toLowerCase() === user

  return <div className="app-shell">
    <aside className="sidebar">
      <a className="brand" href="#home" aria-label="Ajaia home"><span className="brand-mark">a</span><span>ajaia</span></a>
      {filter !== 'shared' && <button className="new-doc" onClick={() => { setNewTitle(''); setNewKind('document'); setCreateOpen(true) }} disabled={busy}><span>+</span> New document</button>}
      <div className="nav-label">WORKSPACE</div>
      <button className={`nav-item ${filter === 'all' ? 'selected' : ''}`} onClick={() => { setAdminOpen(false); setActive(null); setFilter('all') }}><span className="nav-icon">[]</span> All documents <span className="count">{docs.length}</span></button>
      <button className={`nav-item ${filter === 'owned' ? 'selected' : ''}`} onClick={() => { setAdminOpen(false); setActive(null); setFilter('owned') }}><span className="nav-icon">[ ]</span> My documents <span className="count">{owned}</span></button>
      <button className={`nav-item ${filter === 'shared' ? 'selected' : ''}`} onClick={() => { setAdminOpen(false); setActive(null); setFilter('shared') }}><span className="nav-icon">@</span> Shared with me <span className="count">{shared}</span></button>
      {session.role === 'ADMIN' && <><div className="nav-label admin-label">ADMIN</div><button className={`nav-item ${adminOpen ? 'selected' : ''}`} onClick={openAdmin}><span className="nav-icon">A</span> Admin panel</button></>}
      <div className="side-bottom"><div className="side-tip"><span className="tip-star">*</span><strong>A calmer space to think.</strong><p>Good ideas deserve a little room.</p></div><div className="profile"><span className="avatar">{initials(user)}</span><span className="profile-text"><b>{session.role === 'ADMIN' ? 'Administrator' : 'Signed in'}</b><small>{user}</small></span><button className="logout-button" onClick={logout}>Log out</button></div></div>
    </aside>

    <main className="main-area">
      <header className="topbar"><div className="crumb"><span>{adminOpen ? 'Admin' : 'Workspace'}</span><span className="slash">/</span><b>{adminOpen ? 'Overview' : active?.title || 'Documents'}</b></div><div className="top-actions"><span className={`backend-status ${backendStatus}`} title={`Backend health check: ${backendStatus}`}><i />API {backendStatus === 'checking' ? 'checking' : backendStatus}</span><span className="save-state"><i />{notice || 'Ready'}</span>{filter !== 'shared' && <button className="icon-button" title="Import .txt or .md" onClick={() => fileRef.current?.click()}>Import</button>}<input ref={fileRef} type="file" accept=".txt,.md,text/plain,text/markdown" hidden onChange={importFile} /><button className="share-button" onClick={() => { if (active) { setEmail(''); setSelectedInvite(null); setSuggestions([]); setShareOpen(true) } }} disabled={!active}>Share</button>{active && canManage && <button className="delete-doc-button" onClick={() => setDeleteOpen(true)}>Delete</button>}<span className="avatar top-avatar">{initials(user)}</span></div></header>

      {adminOpen ? <AdminPanel users={adminUsers} documents={adminDocs} /> : active && workbookFrom(active.content) ? <SpreadsheetEditor key={active.id} document={active} onSave={saveSpreadsheet} readOnly={!canManage} /> : active ? <div className="editor-layout">
        <div className="editor-head"><div className="title-row"><button className="back-link" onClick={() => setActive(null)} aria-label="Back to documents">Back</button>{canManage ? <input className="title-input" aria-label="Document title" value={active.title} maxLength={120} onChange={(event) => setActive((previous) => ({ ...previous, title: event.target.value }))} onBlur={rename} onKeyDown={(event) => { if (event.key === 'Enter') event.currentTarget.blur() }} /> : <h1>{active.title}</h1>}</div><div className="doc-meta"><span className="doc-type">DOC</span><span>Edited {dateLabel(active.updatedAt)}</span><span className="dot-sep">|</span><span>{canManage ? 'Owned by you' : `Owned by ${active.owner}`}</span></div></div>
        <div className="paper-wrap">{canManage ? <div className="toolbar" role="toolbar" aria-label="Formatting">
          <select aria-label="Text style" defaultValue="p" onMouseDown={() => { const selection = window.getSelection(); if (selection?.rangeCount) selectionRange.current = selection.getRangeAt(0).cloneRange() }} onChange={(event) => applyEditorCommand('formatBlock', event.target.value)}><option value="p">Normal text</option><option value="h1">Heading 1</option><option value="h2">Heading 2</option><option value="h3">Heading 3</option></select><span className="tool-divider" />
          <button title="Bold" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('bold')}><b>B</b></button><button title="Italic" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('italic')}><i>I</i></button><button title="Underline" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('underline')}><u>U</u></button><button title="Strikethrough" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('strikeThrough')}><s>S</s></button><label className="color-tool" title="Text color">A<input aria-label="Text color" type="color" defaultValue="#445249" onMouseDown={() => { const selection = window.getSelection(); if (selection?.rangeCount) selectionRange.current = selection.getRangeAt(0).cloneRange() }} onChange={(event) => applyEditorCommand('foreColor', event.target.value)} /></label><span className="tool-divider" /><button title="Bulleted list" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('insertUnorderedList')}>• List</button><button title="Numbered list" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('insertOrderedList')}>1. List</button><button title="Insert table" onMouseDown={(event) => event.preventDefault()} onClick={insertTable}>Table</button><span className="tool-divider" /><button title="Align left" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('justifyLeft')}>⇤</button><button title="Center align" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('justifyCenter')}>≡</button><button title="Align right" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('justifyRight')}>⇥</button><span className="tool-divider" /><button title="Add link" onMouseDown={(event) => event.preventDefault()} onClick={() => { const url = window.prompt('Enter a link URL'); if (url) applyEditorCommand('createLink', url) }}>Link</button><button title="Undo" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('undo')}>↶</button><button title="Redo" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('redo')}>↷</button><button title="Clear formatting" onMouseDown={(event) => event.preventDefault()} onClick={() => applyEditorCommand('removeFormat')}>Tx</button>
        </div> : <div className="read-only-banner">Read-only access <span>Only the document owner can make changes.</span></div>}<div ref={editorRef} className={`editable ${canManage ? '' : 'editable-readonly'}`} contentEditable={canManage} suppressContentEditableWarning aria-readonly={!canManage} onMouseUp={() => { const selection = window.getSelection(); if (selection?.rangeCount) selectionRange.current = selection.getRangeAt(0).cloneRange() }} onKeyUp={() => { const selection = window.getSelection(); if (selection?.rangeCount) selectionRange.current = selection.getRangeAt(0).cloneRange() }} onInput={canManage ? edit : undefined} onBlur={canManage ? () => { clearTimeout(timer.current); saveContent(active.id, editorRef.current?.innerHTML || '') } : undefined} data-placeholder="Start writing your thoughts..." aria-label="Document content" /></div>
        <div className="editor-foot"><span>Autosaves as you type</span><span>{active.sharedWith?.length ? `Shared with ${active.sharedWith.length} ${active.sharedWith.length === 1 ? 'person' : 'people'}` : 'Only you can see this document'}</span></div>
      </div> : <section className="library"><div className="library-intro"><div><div className="eyebrow">{filter === 'shared' ? 'SHARED WORKSPACE' : 'YOUR SPACE'}</div><h1>{filter === 'shared' ? 'Documents shared with you.' : 'Make room for good ideas.'}</h1><p>{filter === 'shared' ? 'Documents other people have shared with your account.' : 'A quiet place for the work that matters.'}</p></div>{filter !== 'shared' && <button className="primary" onClick={() => { setNewTitle(''); setNewKind('document'); setCreateOpen(true) }} disabled={busy}>+ New document</button>}</div>
        <div className="library-tools"><div className="library-tabs"><button className={filter === 'all' ? 'active-tab' : ''} onClick={() => setFilter('all')}>All documents <span>{docs.length}</span></button><button className={filter === 'owned' ? 'active-tab' : ''} onClick={() => setFilter('owned')}>Owned by me</button><button className={filter === 'shared' ? 'active-tab' : ''} onClick={() => setFilter('shared')}>Shared with me</button></div><label className="search"><span className="search-icon" aria-hidden="true" /><input value={query} onChange={(event) => setQuery(event.target.value)} placeholder="Search documents" /></label></div>
        <div className="table-head"><span>NAME</span><span>SHARING</span><span>LAST EDITED</span><span>OWNER</span><span /></div>
        {loading ? <div className="empty-state"><span className="loader" />Loading your documents...</div> : listed.length ? <div className="doc-list">{listed.map((document) => { const sheet = workbookFrom(document.content); const excerpt = sheet ? `Spreadsheet · ${sheet.sheets.length} ${sheet.sheets.length === 1 ? 'sheet' : 'sheets'}` : document.content?.replace(/<[^>]*>/g, ' ').trim().slice(0, 72) || 'No content yet'; return <button className="doc-row" key={document.id} onClick={() => setActive(document)}><span className="doc-name"><span className="file-icon">{sheet ? 'XLS' : 'DOC'}</span><span><b>{document.title}</b><small>{excerpt}</small></span></span><span className="sharing-cell">{document.sharedWith?.length ? <><span className="avatar mini">{initials(document.sharedWith[0])}</span>{document.sharedWith.length > 1 && <span className="shared-count">+{document.sharedWith.length - 1}</span>} <small>{document.sharedWith.length} shared</small></> : <span className="private-label">Private</span>}</span><span className="date-cell">{dateLabel(document.updatedAt)}</span><span className="owner-cell"><span className="avatar mini">{initials(document.owner)}</span>{document.owner.toLowerCase() === user ? 'You' : document.owner.split('@')[0]}</span><span className="row-more">...</span></button>})}</div> : <div className="empty-state"><span className="empty-mark">*</span><h3>{query ? 'No matches found' : filter === 'shared' ? 'Nothing shared with you yet.' : 'Your space is ready.'}</h3><p>{query ? 'Try another search.' : filter === 'shared' ? 'When someone shares a document with you, it will appear here.' : 'Start with a blank page, or bring in a text or Markdown file.'}</p>{!query && filter !== 'shared' && <div className="empty-actions"><button className="primary" onClick={() => { setNewTitle(''); setNewKind('document'); setCreateOpen(true) }}>+ Create a document</button><button className="secondary" onClick={() => fileRef.current?.click()}>Import a file</button></div>}</div>}
        <div className="library-footer"><span>{listed.length} {listed.length === 1 ? 'document' : 'documents'}</span>{filter !== 'shared' && <span>Files supported: .txt, .md <button onClick={() => fileRef.current?.click()}>Import a file</button></span>}</div>
      </section>}
    </main>

    {notice && <div className="toast" onClick={() => setNotice('')}>{notice}<button aria-label="Dismiss">x</button></div>}
    {createOpen && <div className="modal-backdrop" onMouseDown={(event) => event.target === event.currentTarget && setCreateOpen(false)}><section className="share-modal create-modal"><button className="modal-close" onClick={() => setCreateOpen(false)}>x</button><div className="modal-icon">{newKind === 'spreadsheet' ? 'XLS' : 'DOC'}</div><h2>Create a {newKind === 'spreadsheet' ? 'spreadsheet' : 'document'}</h2><p>Choose a name. You can change it later.</p><div className="kind-picker" role="group" aria-label="New file type"><button type="button" className={newKind === 'document' ? 'kind-selected' : ''} onClick={() => setNewKind('document')}>Document <small>Formatted text</small></button><button type="button" className={newKind === 'spreadsheet' ? 'kind-selected' : ''} onClick={() => setNewKind('spreadsheet')}>Spreadsheet <small>Cells and formulas</small></button></div><form onSubmit={(event) => { event.preventDefault(); create(newTitle, newKind === 'spreadsheet' ? JSON.stringify(newWorkbook()) : '') }}><label htmlFor="new-document-title">{newKind === 'spreadsheet' ? 'Spreadsheet name' : 'Document name'}</label><div className="invite-row"><input id="new-document-title" autoFocus required maxLength={120} placeholder={newKind === 'spreadsheet' ? 'e.g. Budget tracker' : 'e.g. Project notes'} value={newTitle} onChange={(event) => setNewTitle(event.target.value)} /><button className="primary" type="submit" disabled={busy}>Create</button></div></form></section></div>}
    {deleteOpen && active && <div className="modal-backdrop" onMouseDown={(event) => event.target === event.currentTarget && setDeleteOpen(false)}><section className="share-modal confirm-modal" role="alertdialog" aria-modal="true" aria-labelledby="delete-title"><div className="modal-icon delete-icon">!</div><h2 id="delete-title">Delete this document?</h2><p><strong>{active.title}</strong> will be permanently deleted and removed from everyone it was shared with.</p><div className="confirm-actions"><button className="secondary" onClick={() => setDeleteOpen(false)}>Cancel</button><button className="confirm-delete" onClick={deleteDocument}>Yes, delete</button></div></section></div>}
    {tableOpen && active && <div className="modal-backdrop" onMouseDown={(event) => event.target === event.currentTarget && setTableOpen(false)}><section className="share-modal create-modal table-modal" role="dialog" aria-modal="true" aria-labelledby="table-dialog-title"><button className="modal-close" onClick={() => setTableOpen(false)} aria-label="Close">×</button><div className="modal-icon">▦</div><h2 id="table-dialog-title">Insert a table</h2><p>Choose how many rows and columns to add.</p><form onSubmit={confirmInsertTable}><div className="table-size-fields"><label>Rows<input type="number" min="1" max="12" value={tableRows} onChange={(event) => setTableRows(event.target.value)} /></label><label>Columns<input type="number" min="1" max="8" value={tableColumns} onChange={(event) => setTableColumns(event.target.value)} /></label></div><div className="confirm-actions"><button className="secondary" type="button" onClick={() => setTableOpen(false)}>Cancel</button><button className="primary" type="submit">Insert table</button></div></form></section></div>}
    {shareOpen && active && <div className="modal-backdrop" onMouseDown={(event) => event.target === event.currentTarget && setShareOpen(false)}><section className="share-modal"><button className="modal-close" onClick={() => setShareOpen(false)}>x</button><div className="modal-icon">Share</div><h2>Share this document</h2><p>Choose a registered user to share this document with.</p>{canManage ? <form onSubmit={share}><label htmlFor="invite-email">Find a user by email</label><div className="invite-row suggestion-wrap"><input id="invite-email" type="email" required autoComplete="off" placeholder="Start typing an email" value={email} onChange={(event) => { setEmail(event.target.value); setSelectedInvite(null) }} /><button className="primary" type="submit" disabled={!selectedInvite}>Share</button>{suggestions.length > 0 && <div className="suggestions">{suggestions.map((person) => <button type="button" key={person.id} onClick={() => { setEmail(person.email); setSelectedInvite(person); setSuggestions([]) }}><span className="avatar mini">{initials(person.email)}</span><span><b>{person.email}</b><small>Registered user · select to share</small></span></button>)}</div>}{email.trim().length >= 2 && !suggestions.length && !selectedInvite && <div className="suggestion-empty">No registered users found</div>}{selectedInvite && <div className="selected-user">Selected: {selectedInvite.email}</div>}</div></form> : <div className="readonly-note">You have access as a collaborator. Only the owner can share this document.</div>}<div className="people-title">People with access <span>{(active.sharedWith?.length || 0) + 1}</span></div><div className="person-row"><span className="avatar">{initials(active.owner)}</span><div><b>{active.owner === user ? 'You' : active.owner.split('@')[0]}</b><small>{active.owner}</small></div><span className="role">Owner</span></div>{active.sharedWith?.map((person) => <div className="person-row" key={person}><span className="avatar shared-avatar">{initials(person)}</span><div><b>{person.split('@')[0]}</b><small>{person}</small></div><span className="role">Editor</span></div>)}<button className="done-button" onClick={() => setShareOpen(false)}>Done</button></section></div>}
  </div>
}

function SpreadsheetEditor({ document, onSave, readOnly = false }) {
  const [workbook, setWorkbook] = useState(() => workbookFrom(document.content) || newWorkbook())
  const [sheetIndex, setSheetIndex] = useState(0)
  const [selected, setSelected] = useState('A1')
  const [editing, setEditing] = useState(false)
  const [formulaText, setFormulaText] = useState('')
  const [error, setError] = useState('')
  const importRef = useRef(null)
  const cellRef = useRef(null)
  const currentSheet = workbook.sheets[sheetIndex] || workbook.sheets[0]
  const cells = currentSheet?.cells || emptyCells
  const styles = currentSheet?.styles || {}

  useEffect(() => {
    if (readOnly) return undefined
    const timeout = setTimeout(() => onSave(JSON.stringify(workbook)), 650)
    return () => clearTimeout(timeout)
  }, [workbook, onSave, readOnly])

  const setCell = (address, value) => { if (!readOnly) setWorkbook((previous) => ({ ...previous, sheets: previous.sheets.map((sheet, index) => index === sheetIndex ? { ...sheet, cells: { ...sheet.cells, [address]: value } } : sheet) })) }
  const setCellStyle = (key, value) => { if (!readOnly) setWorkbook((previous) => ({ ...previous, sheets: previous.sheets.map((sheet, index) => index === sheetIndex ? { ...sheet, styles: { ...sheet.styles, [selected]: { ...(sheet.styles?.[selected] || {}), [key]: value } } } : sheet) })) }
  const finishEdit = (move = 0) => {
    setCell(selected, formulaText)
    setEditing(false)
    if (move) { const match = selected.match(/^([A-Z]+)(\d+)$/); setSelected(`${match[1]}${Math.max(1, Number(match[2]) + move)}`) }
  }
  const moveCell = (rowDelta, colDelta) => {
    const match = selected.match(/^([A-Z]+)(\d+)$/)
    const row = Math.max(1, Number(match[2]) + rowDelta)
    const col = Math.max(0, columnIndex(match[1]) + colDelta)
    setSelected(`${columnName(col)}${row}`)
  }
  const addSheet = () => {
    if (readOnly) return
    const next = workbook.sheets.length + 1
    setWorkbook((previous) => ({ ...previous, sheets: [...previous.sheets, { name: `Sheet ${next}`, cells: {}, styles: {} }] }))
    setSheetIndex(workbook.sheets.length)
  }
  const importXlsx = async (event) => {
    if (readOnly) return
    const file = event.target.files?.[0]
    if (!file) return
    try {
      setWorkbook(await parseXlsxFile(file)); setSheetIndex(0); setSelected('A1'); setError('Workbook imported')
    } catch (exception) { setError(`Could not import workbook: ${exception.message}`) }
    event.target.value = ''
  }
  const exportXlsx = async () => {
    try {
      const { zipSync, strToU8 } = await import('fflate')
      const archive = zipSync(Object.fromEntries(Object.entries(workbookToXlsxXml(workbook)).map(([path, xml]) => [path, strToU8(xml)])), { level: 6 })
      const link = window.document.createElement('a'); link.href = URL.createObjectURL(new Blob([archive], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })); link.download = `${document.title || 'spreadsheet'}.xlsx`; window.document.body.appendChild(link); link.click(); setTimeout(() => { URL.revokeObjectURL(link.href); link.remove() }, 2000); setError('Workbook exported')
    } catch (exception) { setError(`Could not export workbook: ${exception.message}`) }
  }

  return <section className="spreadsheet-layout">
    <div className="spreadsheet-heading"><div><div className="eyebrow">SPREADSHEET</div><h1>{document.title}</h1><p>{readOnly ? 'Read-only access · only the document owner can make changes.' : <>Enter values or formulas like <code>=SUM(A1:A5)</code>.</>}</p></div><div className="spreadsheet-actions">{!readOnly && <><button className="secondary" onClick={() => importRef.current?.click()}>Import .xlsx</button><input ref={importRef} type="file" accept=".xlsx" hidden onChange={importXlsx} /></>}<button className="primary" onClick={exportXlsx}>Export .xlsx</button></div></div>
    <div className="sheet-toolbar"><span className="cell-address">{selected}</span><input aria-label="Formula bar" readOnly={readOnly} value={String(cells[selected] ?? '')} onChange={(event) => setCell(selected, event.target.value)} onKeyDown={(event) => event.key === 'Enter' && moveCell(1,0)} placeholder="Value or formula (start with =)..." />{!readOnly && <><button title="Bold" onClick={() => setCellStyle('bold', !styles[selected]?.bold)}><b>B</b></button><label title="Text color">A<input aria-label="Cell text color" type="color" value={styles[selected]?.color || '#23362b'} onChange={(event) => setCellStyle('color', event.target.value)} /></label><label title="Cell fill color">Fill<input aria-label="Cell background color" type="color" value={styles[selected]?.background || '#ffffff'} onChange={(event) => setCellStyle('background', event.target.value)} /></label></>}</div>
    {error && <div className="sheet-feedback" role="status">{error}<button onClick={() => setError('')}>Dismiss</button></div>}
    <div className="sheet-grid-scroll"><table className="spreadsheet-grid"><thead><tr><th className="row-number corner">#</th>{Array.from({ length: 16 }, (_, col) => <th key={col}>{columnName(col)}</th>)}</tr></thead><tbody>{Array.from({ length: 60 }, (_, row) => <tr key={row}><th className="row-number">{row + 1}</th>{Array.from({ length: 16 }, (_, col) => {
      const address = `${columnName(col)}${row + 1}`; const isSelected = selected === address
      const shown = formulaValue(cells[address], cells)
      return <td key={address} className={isSelected ? 'selected-cell' : ''} style={styles[address] ? { color: styles[address].color, backgroundColor: styles[address].background, fontWeight: styles[address].bold ? 700 : 400 } : undefined} onClick={() => { if (editing) finishEdit(); setSelected(address) }} onDoubleClick={readOnly ? undefined : () => { setSelected(address); setFormulaText(String(cells[address] ?? '')); setEditing(true); setTimeout(() => cellRef.current?.focus(), 0) }} onKeyDown={(event) => { if (!isSelected || editing) return; if (!readOnly && (event.key === 'Enter' || event.key === 'F2')) { setFormulaText(String(cells[address] ?? '')); setEditing(true); event.preventDefault() } else if (event.key === 'ArrowDown') moveCell(1,0); else if (event.key === 'ArrowUp') moveCell(-1,0); else if (event.key === 'ArrowLeft') moveCell(0,-1); else if (event.key === 'ArrowRight') moveCell(0,1); else if (!readOnly && event.key.length === 1) { setSelected(address); setFormulaText(event.key); setEditing(true) } }} tabIndex={isSelected ? 0 : -1}>
        {isSelected && editing ? <input ref={cellRef} autoFocus value={formulaText} onChange={(event) => setFormulaText(event.target.value)} onBlur={() => finishEdit()} onKeyDown={(event) => { if (event.key === 'Enter') { event.preventDefault(); finishEdit(1) } if (event.key === 'Escape') setEditing(false) }} /> : shown}
      </td>
    })}</tr>)}</tbody></table></div>
    <div className="sheet-tabs">{workbook.sheets.map((sheet, index) => <button key={`${sheet.name}-${index}`} className={index === sheetIndex ? 'sheet-tab active-sheet' : 'sheet-tab'} onClick={() => { if (editing) finishEdit(); setSheetIndex(index); setSelected('A1') }}>{sheet.name}</button>)}{!readOnly && <button className="add-sheet" onClick={addSheet} aria-label="Add sheet">+</button>}<span>{readOnly ? 'Read-only access' : 'Autosaves to your workspace'}</span></div>
  </section>
}

function AdminDashboard({ users, documents, loading, error, onLogout }) {
  const [userSearch, setUserSearch] = useState('')
  const [docSearch, setDocSearch] = useState('')
  const allShared = documents.reduce((total, document) => total + (document.sharedWith?.length || 0), 0)
  const sharedDocs = documents.filter((document) => document.sharedWith?.length)
  const visibleUsers = users.filter((account) => account.email.toLowerCase().includes(userSearch.toLowerCase()))
  const visibleDocs = documents.filter((document) => `${document.title} ${document.owner} ${(document.sharedWith || []).join(' ')}`.toLowerCase().includes(docSearch.toLowerCase()))
  return <div className="admin-shell">
    <aside className="admin-rail"><a className="admin-brand" href="#admin-overview"><span className="admin-mark">A<span>!</span></span><span>ajaia<small>CONTROL ROOM</small></span></a><div className="admin-rail-label">ADMINISTRATION</div><a className="admin-nav active" href="#admin-overview"><span>▦</span> Overview</a><a className="admin-nav" href="#admin-people"><span>♙</span> People <b>{users.length}</b></a><a className="admin-nav" href="#admin-documents"><span>▤</span> Documents <b>{documents.length}</b></a><a className="admin-nav" href="#admin-network"><span>⌘</span> Sharing network</a><div className="admin-rail-bottom"><span className="admin-secure"><i /> Restricted access</span><button onClick={onLogout}>↪ <span>Log out</span></button></div></aside>
    <main className="admin-main" id="admin-overview"><header className="admin-topbar"><div><span className="admin-crumb">WORKSPACE CONTROL <b>/</b> ADMIN DASHBOARD</span><h1>Admin Dashboard <span>ADMIN</span></h1></div><div className="admin-top-user"><span className="admin-avatar">A</span><div><b>Administrator</b><small>admin@gmail.com</small></div></div></header>
      <section className="admin-content"><div className="admin-welcome"><div><div className="admin-eyebrow"><i /> ADMINISTRATOR ACCESS</div><h2>Workspace overview</h2><p>Monitor accounts, documents and sharing activity across Ajaia.</p></div><div className="admin-live"><span /> LIVE DATA</div></div>
        {error && <div className="admin-error">Could not load admin data: {error}</div>}
        <div className="admin-metrics"><article><span className="metric-icon">♙</span><div><small>REGISTERED USERS</small><strong>{loading ? '—' : users.length}</strong><em>Accounts in the workspace</em></div><span className="metric-mark">01</span></article><article><span className="metric-icon">▤</span><div><small>ALL DOCUMENTS</small><strong>{loading ? '—' : documents.length}</strong><em>Across every account</em></div><span className="metric-mark">02</span></article><article><span className="metric-icon">↗</span><div><small>SHARED DOCUMENTS</small><strong>{loading ? '—' : sharedDocs.length}</strong><em>{allShared} total access grants</em></div><span className="metric-mark">03</span></article></div>
        <section className="admin-panel-card network-card" id="admin-network"><div className="admin-card-heading"><div><span className="admin-section-kicker">COLLABORATION MAP</span><h3>Who shares with whom</h3><p>Document owners and the people they have granted access.</p></div><span className="network-legend"><i /> Account <i className="legend-admin" /> Admin <i className="legend-edge" /> Shared access</span></div><ShareNetwork users={users} documents={documents} /></section>
        <section className="admin-panel-card" id="admin-people"><div className="admin-card-heading"><div><span className="admin-section-kicker">ACCOUNT DIRECTORY</span><h3>All users <span className="admin-count">{users.length}</span></h3><p>Roles and documents owned by each account.</p></div><label className="admin-search"><span>⌕</span><input value={userSearch} onChange={(event) => setUserSearch(event.target.value)} placeholder="Find an account" /></label></div><div className="admin-table-scroll"><table className="admin-directory"><thead><tr><th>ACCOUNT</th><th>ACCESS LEVEL</th><th>JOINED</th><th>DOCUMENTS</th></tr></thead><tbody>{visibleUsers.map((account) => <tr key={account.id}><td><span className="admin-person"><span className={`admin-avatar ${account.role === 'ADMIN' ? 'admin-avatar-red' : ''}`}>{initials(account.email)}</span><span><b>{account.email}</b><small>{account.role === 'ADMIN' ? 'Platform administrator' : 'Workspace member'}</small></span></span></td><td><span className={`admin-role ${account.role === 'ADMIN' ? 'role-admin' : ''}`}>{account.role}</span></td><td>{dateLabel(account.createdAt)}</td><td>{documents.filter((document) => document.owner.toLowerCase() === account.email.toLowerCase()).length}</td></tr>)}{!visibleUsers.length && <tr><td colSpan="4" className="admin-empty">No matching accounts.</td></tr>}</tbody></table></div></section>
        <section className="admin-panel-card" id="admin-documents"><div className="admin-card-heading"><div><span className="admin-section-kicker">WORKSPACE CONTENT</span><h3>All documents <span className="admin-count">{documents.length}</span></h3><p>Read-only view of document ownership and access.</p></div><label className="admin-search"><span>⌕</span><input value={docSearch} onChange={(event) => setDocSearch(event.target.value)} placeholder="Search documents" /></label></div><div className="admin-table-scroll"><table className="admin-directory admin-doc-directory"><thead><tr><th>DOCUMENT</th><th>OWNER</th><th>SHARED WITH</th><th>LAST UPDATED</th></tr></thead><tbody>{visibleDocs.map((document) => <tr key={document.id}><td><span className="admin-document-name"><span>{workbookFrom(document.content) ? 'XLS' : 'DOC'}</span><b>{document.title}</b></span></td><td>{document.owner}</td><td><div className="admin-shares">{document.sharedWith?.length ? document.sharedWith.map((email) => <span key={email}><i>{initials(email)}</i>{email}</span>) : <small>Private</small>}</div></td><td>{dateLabel(document.updatedAt)}</td></tr>)}{!visibleDocs.length && <tr><td colSpan="4" className="admin-empty">No matching documents.</td></tr>}</tbody></table></div></section>
        <footer className="admin-foot"><span>AJAIA WORKSPACE CONTROL</span><span>Read-only administrator view · {users.length} accounts · {documents.length} documents</span></footer>
      </section>
    </main>
  </div>
}

function ShareNetwork({ users, documents }) {
  const labels = new Map(users.map((account) => [account.email.toLowerCase(), account.email]))
  documents.forEach((document) => { labels.set(document.owner.toLowerCase(), document.owner); document.sharedWith?.forEach((email) => labels.set(email.toLowerCase(), email)) })
  const nodes = [...labels.keys()]
  const edgeMap = new Map()
  documents.forEach((document) => (document.sharedWith || []).forEach((email) => {
    const owner = document.owner.toLowerCase(); const shared = email.toLowerCase()
    if (owner === shared) return
    const key = [owner, shared].sort().join('|')
    if (!edgeMap.has(key)) edgeMap.set(key, { from: owner, to: shared, count: 0, titles: [] })
    const edge = edgeMap.get(key); edge.count++; edge.titles.push(document.title)
  }))
  const width = Math.max(860, Math.ceil(nodes.length / 3) * 0 + 860)
  const height = Math.max(185, Math.ceil(nodes.length / 3) * 130 + 42)
  const pos = (index) => ({ x: 150 + (index % 3) * 280, y: 75 + Math.floor(index / 3) * 130 })
  return <div className="network-stage">{edgeMap.size === 0 && <div className="network-empty"><span>○</span><b>No document shares yet</b><small>Sharing links will appear here when an owner invites a workspace member.</small></div>}<svg className="network-svg" viewBox={`0 0 ${width} ${height}`} role="img" aria-label={`${nodes.length} accounts and ${edgeMap.size} sharing connections`}>
    {[...edgeMap.values()].map((edge) => { const from = pos(nodes.indexOf(edge.from)); const to = pos(nodes.indexOf(edge.to)); const middleX = (from.x + to.x) / 2; const middleY = (from.y + to.y) / 2 - 18; return <g className="network-edge" key={`${edge.from}-${edge.to}`}><path d={`M ${from.x} ${from.y} Q ${middleX} ${middleY} ${to.x} ${to.y}`} /><text x={middleX} y={middleY - 7}>{edge.count} {edge.count === 1 ? 'doc' : 'docs'}</text></g> })}
    {nodes.map((email, index) => { const point = pos(index); const isAdmin = users.find((account) => account.email.toLowerCase() === email)?.role === 'ADMIN'; return <g key={email} className={`network-node ${isAdmin ? 'network-node-admin' : ''}`} transform={`translate(${point.x},${point.y})`}><rect x="-102" y="-27" width="204" height="54" rx="11" /><circle cx="-76" cy="0" r="15" /><text className="node-initial" x="-76" y="4">{initials(labels.get(email))}</text><text className="node-email" x="-53" y="-2">{labels.get(email)}</text><text className="node-role" x="-53" y="13">{isAdmin ? 'ADMIN' : 'WORKSPACE MEMBER'}</text></g> })}
  </svg></div>
}

function AuthPage({ onAuthenticated }) {
  const [mode, setMode] = useState('login')
  const [email, setEmail] = useState('')
  const [password, setPassword] = useState('')
  const [message, setMessage] = useState('')
  const [busy, setBusy] = useState(false)
  const submit = async (event) => {
    event.preventDefault(); setBusy(true); setMessage('')
    try {
      const result = await api(`/auth/${mode}`, null, { method: 'POST', body: JSON.stringify({ email, password }) })
      onAuthenticated(result)
    } catch (error) { setMessage(error.message) }
    finally { setBusy(false) }
  }
  return <main className="auth-screen"><section className="auth-story"><a className="brand" href="#home"><span className="brand-mark">a</span><span>ajaia</span></a><div className="auth-copy"><div className="eyebrow">A QUIET SPACE FOR SHARED WORK</div><h1>Make room for<br />good ideas.</h1><p>Write, shape, and share your team's thinking in one thoughtful space.</p><div className="auth-decoration"><span /><span /><span /></div></div><div className="auth-foot">Ajaia Documents</div></section><section className="auth-panel"><form className="auth-card" onSubmit={submit}><div className="auth-eyebrow">{mode === 'login' ? 'WELCOME BACK' : 'GET STARTED'}</div><h2>{mode === 'login' ? 'Sign in to your space' : 'Create your account'}</h2><p>{mode === 'login' ? 'Enter your email and password to continue.' : 'Start with your email. You can use a simple password.'}</p><label htmlFor="auth-email">Email address</label><input id="auth-email" type="email" required autoComplete="email" value={email} onChange={(event) => setEmail(event.target.value)} placeholder="you@example.com" /><label htmlFor="auth-password">Password</label><input id="auth-password" type="password" required minLength={1} maxLength={72} autoComplete={mode === 'login' ? 'current-password' : 'new-password'} value={password} onChange={(event) => setPassword(event.target.value)} placeholder="Enter your password" /><small className="password-help">Simple passwords such as 1234 are accepted.</small>{message && <div className="auth-error" role="alert">{message}</div>}<button className="primary auth-submit" type="submit" disabled={busy}>{busy ? 'Please wait...' : mode === 'login' ? 'Sign in' : 'Create account'}</button><div className="auth-switch">{mode === 'login' ? "New to Ajaia?" : 'Already have an account?'} <button type="button" onClick={() => { setMode(mode === 'login' ? 'register' : 'login'); setMessage('') }}>{mode === 'login' ? 'Create an account' : 'Sign in'}</button></div><div className="admin-hint">Admin demo account: <b>admin@ajaia.com</b> / <b>1234</b></div></form></section></main>
}

function AdminPanel({ users, documents }) {
  return <section className="admin-panel"><div className="library-intro"><div><div className="eyebrow">ADMINISTRATION</div><h1>Workspace overview.</h1><p>Registered accounts and documents across the workspace.</p></div><div className="admin-stats"><div><b>{users.length}</b><span>USERS</span></div><div><b>{documents.length}</b><span>DOCUMENTS</span></div></div></div><h2 className="admin-section-title">Users</h2><div className="admin-table"><div className="admin-table-head"><span>EMAIL</span><span>ROLE</span><span>JOINED</span><span>DOCUMENTS</span></div>{users.map((account) => <div className="admin-user-row" key={account.id}><span className="admin-email"><span className="avatar mini">{initials(account.email)}</span>{account.email}</span><span><span className={`role-pill ${account.role.toLowerCase()}`}>{account.role}</span></span><span>{dateLabel(account.createdAt)}</span><span>{documents.filter((document) => document.owner.toLowerCase() === account.email.toLowerCase()).length}</span></div>)}</div><h2 className="admin-section-title docs-title">All documents</h2><div className="admin-table"><div className="admin-table-head admin-doc-head"><span>DOCUMENT</span><span>OWNER</span><span>SHARED WITH</span><span>LAST EDITED</span></div>{documents.map((document) => <div className="admin-user-row admin-doc-row" key={document.id}><span>{document.title}</span><span>{document.owner}</span><span>{document.sharedWith?.length ? document.sharedWith.join(', ') : 'Private'}</span><span>{dateLabel(document.updatedAt)}</span></div>)}</div></section>
}

function escapeHtml(text) { return text.replace(/[&<>"']/g, (character) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[character]) }

export default App
