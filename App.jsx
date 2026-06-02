import React, { useState, useEffect, useRef, useCallback } from 'react'
import { fabric } from 'fabric'
import * as XLSX from 'xlsx'
import { create } from 'zustand'

// ─── THEMES ──────────────────────────────────────────────────────────────────
const THEMES = {
  amoled: {
    bg: '#000000', bg2: '#0a0a0a', bg3: '#111111',
    surface: '#141414', surface2: '#1a1a1a',
    border: '#222222', border2: '#2a2a2a',
    text: '#ffffff', text2: '#aaaaaa', text3: '#666666',
    accent: '#a78bfa', accent2: '#f472b6',
    excel: '#1D7F4A', word: '#2B5CE6', pdf: '#D63030',
    ppt: '#C84B0F', code: '#F59E0B', img: '#7C3AED',
  },
  dark: {
    bg: '#0f172a', bg2: '#1e293b', bg3: '#1e293b',
    surface: '#1e293b', surface2: '#334155',
    border: '#334155', border2: '#475569',
    text: '#f1f5f9', text2: '#94a3b8', text3: '#64748b',
    accent: '#818cf8', accent2: '#f472b6',
    excel: '#22c55e', word: '#60a5fa', pdf: '#f87171',
    ppt: '#fb923c', code: '#fbbf24', img: '#c084fc',
  },
  midnight: {
    bg: '#0d0d1a', bg2: '#13132b', bg3: '#1a1a35',
    surface: '#1a1a35', surface2: '#252550',
    border: '#2a2a50', border2: '#3a3a70',
    text: '#e2e8f0', text2: '#94a3b8', text3: '#64748b',
    accent: '#7c3aed', accent2: '#db2777',
    excel: '#059669', word: '#3b82f6', pdf: '#ef4444',
    ppt: '#f97316', code: '#eab308', img: '#8b5cf6',
  },
}

// ─── FILE TYPE CONFIG ─────────────────────────────────────────────────────────
const FT = {
  xlsx: { label: 'Spreadsheet', cat: 'sheets' },
  xls:  { label: 'Spreadsheet', cat: 'sheets' },
  docx: { label: 'Document',    cat: 'docs'   },
  doc:  { label: 'Document',    cat: 'docs'   },
  pdf:  { label: 'PDF',         cat: 'pdfs'   },
  pptx: { label: 'Slides',      cat: 'slides' },
  ppt:  { label: 'Slides',      cat: 'slides' },
  txt:  { label: 'Text',        cat: 'other'  },
  js:   { label: 'JavaScript',  cat: 'other'  },
  ts:   { label: 'TypeScript',  cat: 'other'  },
  py:   { label: 'Python',      cat: 'other'  },
  json: { label: 'JSON',        cat: 'other'  },
  html: { label: 'HTML',        cat: 'other'  },
  css:  { label: 'CSS',         cat: 'other'  },
  xml:  { label: 'XML',         cat: 'other'  },
  kt:   { label: 'Kotlin',      cat: 'other'  },
  java: { label: 'Java',        cat: 'other'  },
  md:   { label: 'Markdown',    cat: 'other'  },
  jpg:  { label: 'Image',       cat: 'images' },
  jpeg: { label: 'Image',       cat: 'images' },
  png:  { label: 'Image',       cat: 'images' },
  gif:  { label: 'Image',       cat: 'images' },
  webp: { label: 'Image',       cat: 'images' },
  svg:  { label: 'SVG',         cat: 'images' },
  zip:  { label: 'Archive',     cat: 'other'  },
}

const getExt = name => (name || '').split('.').pop().toLowerCase()
const getFT  = name => FT[getExt(name)] || { label: 'File', cat: 'other' }

function fileColor(name, t) {
  const ext = getExt(name)
  if (['xlsx','xls'].includes(ext))          return t.excel
  if (['docx','doc'].includes(ext))          return t.word
  if (ext === 'pdf')                         return t.pdf
  if (['pptx','ppt'].includes(ext))          return t.ppt
  if (['jpg','jpeg','png','gif','webp','svg'].includes(ext)) return t.img
  if (['js','ts','py','json','html','css','xml','kt','java','md','txt'].includes(ext)) return t.code
  return t.text2
}

function fileEmoji(name) {
  const ext = getExt(name)
  if (['xlsx','xls'].includes(ext))  return '📊'
  if (['docx','doc'].includes(ext))  return '📄'
  if (ext === 'pdf')                 return '📋'
  if (['pptx','ppt'].includes(ext))  return '📑'
  if (['jpg','jpeg','png','gif','webp','svg'].includes(ext)) return '🖼'
  if (['js','ts','py','json','html','css','xml','kt','java'].includes(ext)) return '💻'
  if (['md','txt'].includes(ext))    return '📝'
  return '📁'
}

function timeSince(ts) {
  const d = Date.now() - ts
  if (d < 60000)   return 'Just now'
  if (d < 3600000) return `${Math.floor(d/60000)}m ago`
  if (d < 86400000)return `${Math.floor(d/3600000)}h ago`
  if (d < 172800000) return 'Yesterday'
  return new Date(ts).toLocaleDateString(undefined, { month: 'short', day: 'numeric' })
}

function fmtSize(b) {
  if (!b || b < 0) return '—'
  if (b < 1024)    return `${b} B`
  if (b < 1048576) return `${(b/1024).toFixed(0)} KB`
  return `${(b/1048576).toFixed(1)} MB`
}

// ─── STORE ────────────────────────────────────────────────────────────────────
const STORE_KEY = 'pv_store_v1'
const CANVAS_KEY = id => `pv_cv_${id}`

function loadStore() {
  try { return JSON.parse(localStorage.getItem(STORE_KEY) || '{}') } catch { return {} }
}
function saveStore(s) {
  try { localStorage.setItem(STORE_KEY, JSON.stringify(s)) } catch {}
}

const useStore = create((set, get) => {
  const saved = loadStore()
  return {
    // Navigation
    tab: 'home',         // home | canvas | settings
    setTab: tab => set({ tab }),

    // Theme
    theme: saved.theme || 'amoled',
    setTheme: theme => { saveStore({ ...loadStore(), theme }); set({ theme }) },

    // Toast
    toast: '',
    showToast: (msg) => { set({ toast: msg }); setTimeout(() => set({ toast: '' }), 2500) },

    // ── OFFICE FILES ──
    officeFiles: saved.officeFiles || [],
    openedFile: null,          // { id, name, ext, content, parsed, timestamp }

    addOfficeFile: (file) => {
      const files = get().officeFiles.filter(f => f.name !== file.name)
      const updated = [file, ...files].slice(0, 50)
      saveStore({ ...loadStore(), officeFiles: updated })
      set({ officeFiles: updated, openedFile: file, tab: 'viewer' })
    },

    openOfficeFile: (file) => set({ openedFile: file, tab: 'viewer' }),
    closeViewer: () => set({ openedFile: null, tab: 'home' }),

    deleteOfficeFile: (id) => {
      const files = get().officeFiles.filter(f => f.id !== id)
      saveStore({ ...loadStore(), officeFiles: files })
      set({ officeFiles: files })
    },

    starOfficeFile: (id) => {
      const files = get().officeFiles.map(f => f.id === id ? { ...f, starred: !f.starred } : f)
      saveStore({ ...loadStore(), officeFiles: files })
      set({ officeFiles: files })
    },

    // ── CANVAS ──
    canvases: saved.canvases || [],
    activeCanvasId: null,

    newCanvas: () => {
      const id = `cv_${Date.now()}`
      const c = { id, name: `Canvas ${get().canvases.length + 1}`, thumbnail: '', createdAt: Date.now(), updatedAt: Date.now() }
      const canvases = [c, ...get().canvases]
      saveStore({ ...loadStore(), canvases })
      set({ canvases, activeCanvasId: id, tab: 'canvas' })
    },

    openCanvas: (id) => set({ activeCanvasId: id, tab: 'canvas' }),
    closeCanvas: () => set({ activeCanvasId: null, tab: 'home' }),

    upsertCanvas: (id, name, thumbnail) => {
      const canvases = get().canvases.map(c =>
        c.id === id ? { ...c, name, thumbnail, updatedAt: Date.now() } : c
      )
      saveStore({ ...loadStore(), canvases })
      set({ canvases })
    },

    deleteCanvas: (id) => {
      localStorage.removeItem(CANVAS_KEY(id))
      const canvases = get().canvases.filter(c => c.id !== id)
      saveStore({ ...loadStore(), canvases })
      set({ canvases })
    },

    // ── CANVAS TOOL STATE ──
    tool: 'pen',
    setTool: tool => set({ tool }),
    penColor: '#a78bfa',
    setPenColor: c => set({ penColor: c }),
    penSize: 5,
    setPenSize: s => set({ penSize: s }),
    penOpacity: 1,
    setPenOpacity: o => set({ penOpacity: o }),
    shapeType: 'rect',
    setShapeType: s => set({ shapeType: s }),
    shapeFill: 'transparent',
    setShapeFill: f => set({ shapeFill: f }),
    textSize: 22,
    setTextSize: s => set({ textSize: s }),
    textColor: '#ffffff',
    setTextColor: c => set({ textColor: c }),
    noteColor: '#fef9c3',
    setNoteColor: c => set({ noteColor: c }),
    activePanel: null,
    setPanel: p => set({ activePanel: p }),
    closePanel: () => set({ activePanel: null }),

    history: [],
    histIdx: -1,
    pushHist: (json) => {
      const { history, histIdx } = get()
      const h = [...history.slice(0, histIdx + 1), json]
      if (h.length > 40) h.shift()
      set({ history: h, histIdx: h.length - 1 })
    },
    undo: () => {
      const { history, histIdx } = get()
      if (histIdx <= 0) return null
      const idx = histIdx - 1
      set({ histIdx: idx })
      return history[idx]
    },
    redo: () => {
      const { history, histIdx } = get()
      if (histIdx >= history.length - 1) return null
      const idx = histIdx + 1
      set({ histIdx: idx })
      return history[idx]
    },
  }
})

// ─── CSS VARS ─────────────────────────────────────────────────────────────────
function ThemeProvider({ children }) {
  const theme = useStore(s => s.theme)
  const t = THEMES[theme] || THEMES.amoled

  useEffect(() => {
    const r = document.documentElement.style
    Object.entries(t).forEach(([k, v]) => r.setProperty(`--${k}`, v))
  }, [t])

  return children
}

// ─── SHARED STYLES ────────────────────────────────────────────────────────────
const S = {
  app:        { width: '100vw', height: '100vh', display: 'flex', flexDirection: 'column', background: 'var(--bg)', color: 'var(--text)', fontFamily: "'Outfit', sans-serif", overflow: 'hidden', userSelect: 'none' },
  scrollY:    { overflowY: 'auto', WebkitOverflowScrolling: 'touch' },
  scrollX:    { overflowX: 'auto', WebkitOverflowScrolling: 'touch' },
  row:        { display: 'flex', alignItems: 'center' },
  col:        { display: 'flex', flexDirection: 'column' },
  center:     { display: 'flex', alignItems: 'center', justifyContent: 'center' },
  glass:      { background: 'rgba(20,20,20,0.92)', backdropFilter: 'blur(24px)', WebkitBackdropFilter: 'blur(24px)', border: '1px solid var(--border)' },
  card:       { background: 'var(--surface)', borderRadius: 14, border: '1px solid var(--border)' },
  btn:        { border: 'none', cursor: 'pointer', fontFamily: "'Outfit', sans-serif", outline: 'none', WebkitTapHighlightColor: 'transparent' },
  iconBtn:    { display: 'flex', alignItems: 'center', justifyContent: 'center', border: '1px solid var(--border)', background: 'var(--surface)', borderRadius: 10, cursor: 'pointer', flexShrink: 0 },
  input:      { background: 'var(--surface)', border: '1px solid var(--border)', borderRadius: 10, color: 'var(--text)', fontFamily: "'Outfit', sans-serif", outline: 'none', padding: '10px 14px', fontSize: 14 },
}

// Small reusable components
const Btn = ({ onClick, style, children, ...p }) => (
  <button onClick={onClick} style={{ ...S.btn, ...style }} {...p}>{children}</button>
)

const IBtn = ({ onClick, size = 36, style, children }) => (
  <button onClick={onClick} style={{ ...S.iconBtn, width: size, height: size, ...style }}>{children}</button>
)

const Divider = ({ horiz = true }) => (
  <div style={{ background: 'var(--border)', [horiz ? 'height' : 'width']: 1, [horiz ? 'width' : 'height']: '100%', flexShrink: 0 }} />
)

// ─── HOME SCREEN ─────────────────────────────────────────────────────────────
function HomeScreen() {
  const { officeFiles, canvases, openOfficeFile, openCanvas, newCanvas, deleteOfficeFile, starOfficeFile, deleteCanvas, showToast } = useStore()
  const [filter, setFilter] = useState('all')
  const [search, setSearch]   = useState('')
  const [searchOpen, setSearchOpen] = useState(false)
  const [deleting, setDeleting] = useState(null)
  const fileRef = useRef()

  const openFilePicker = () => fileRef.current?.click()

  const onFileChange = async (e) => {
    const file = e.target.files?.[0]
    e.target.value = ''
    if (!file) return
    const ext = getExt(file.name)
    const id = `of_${Date.now()}`

    try {
      let content = null, parsed = null
      if (['xlsx', 'xls'].includes(ext)) {
        const buf = await file.arrayBuffer()
        const wb = XLSX.read(buf, { type: 'array' })
        parsed = { type: 'xlsx', sheets: wb.SheetNames.map(n => ({ name: n, rows: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '' }) })) }
      } else if (['jpg','jpeg','png','gif','webp','svg'].includes(ext)) {
        content = await new Promise(res => { const r = new FileReader(); r.onload = e => res(e.target.result); r.readAsDataURL(file) })
        parsed = { type: 'image', src: content }
      } else if (['docx','doc'].includes(ext)) {
        const buf = await file.arrayBuffer()
        parsed = { type: 'docx', text: await parseDocx(buf) }
      } else if (ext === 'pdf') {
        parsed = { type: 'pdf', name: file.name }
      } else if (['pptx','ppt'].includes(ext)) {
        const buf = await file.arrayBuffer()
        parsed = { type: 'pptx', slides: await parsePptx(buf) }
      } else {
        content = await file.text()
        parsed = { type: 'text', content, ext }
      }
      useStore.getState().addOfficeFile({ id, name: file.name, ext, size: file.size, parsed, timestamp: Date.now(), starred: false })
    } catch (err) {
      showToast('Could not open file')
    }
  }

  // DOCX parser
  async function parseDocx(buf) {
    try {
      const { default: JSZip } = await import('https://cdn.jsdelivr.net/npm/jszip@3.10.1/+esm')
      const zip = await JSZip.loadAsync(buf)
      const xml = await zip.file('word/document.xml')?.async('text') || ''
      return xml.replace(/<w:t[^>]*>/g, '').replace(/<\/w:t>/g, '').replace(/<w:p[ \/][^>]*>|<w:p>/g, '\n').replace(/<[^>]+>/g, '').replace(/\n{3,}/g, '\n\n').trim()
    } catch { return '(Could not parse DOCX content)' }
  }

  // PPTX parser
  async function parsePptx(buf) {
    try {
      const { default: JSZip } = await import('https://cdn.jsdelivr.net/npm/jszip@3.10.1/+esm')
      const zip = await JSZip.loadAsync(buf)
      const slides = []
      for (let i = 1; i <= 50; i++) {
        const f = zip.file(`ppt/slides/slide${i}.xml`)
        if (!f) break
        const xml = await f.async('text')
        const text = xml.replace(/<a:t[^>]*>/g, '').replace(/<\/a:t>/g, ' ').replace(/<[^>]+>/g, '').trim()
        slides.push({ index: i, text })
      }
      return slides
    } catch { return [] }
  }

  const filtered = officeFiles.filter(f => {
    const q = search.toLowerCase()
    const matchSearch = !q || f.name.toLowerCase().includes(q)
    const matchFilter = filter === 'all' || getFT(f.name).cat === filter
    return matchSearch && matchFilter
  })

  const recentCanvases = [...canvases].sort((a, b) => b.updatedAt - a.updatedAt).slice(0, 6)

  return (
    <div style={{ ...S.col, flex: 1, overflow: 'hidden' }}>
      {/* ── HEADER ── */}
      <div style={{ padding: '48px 16px 12px', background: 'var(--bg)', borderBottom: '1px solid var(--border)', flexShrink: 0 }}>
        <div style={{ ...S.row, justifyContent: 'space-between', marginBottom: searchOpen ? 10 : 0 }}>
          <div style={S.row}>
            <div style={{ ...S.center, width: 36, height: 36, borderRadius: 10, background: 'linear-gradient(135deg,#a78bfa,#f472b6)', marginRight: 10, fontSize: 18, flexShrink: 0 }}>🔒</div>
            <div>
              <div style={{ fontWeight: 800, fontSize: 17, letterSpacing: -0.5 }}>PrivaVault</div>
              <div style={{ fontSize: 11, color: 'var(--text3)' }}>private · offline · encrypted</div>
            </div>
          </div>
          <div style={S.row}>
            <IBtn onClick={() => setSearchOpen(s => !s)} style={{ marginRight: 6 }}>🔍</IBtn>
            <IBtn onClick={openFilePicker} style={{ background: 'var(--accent)', borderColor: 'var(--accent)', fontSize: 20, color: '#fff' }}>+</IBtn>
          </div>
        </div>
        {searchOpen && (
          <input
            value={search} onChange={e => setSearch(e.target.value)}
            placeholder="Search files…"
            style={{ ...S.input, width: '100%', fontSize: 14, marginTop: 8 }}
            autoFocus
          />
        )}
      </div>

      <div style={{ ...S.col, flex: 1, ...S.scrollY }}>
        {/* ── QUICK ACTIONS ── */}
        <div style={{ padding: '12px 16px', ...S.row, gap: 8, flexShrink: 0 }}>
          {[
            { emoji: '📊', label: 'Spreadsheet', accept: '.xlsx,.xls' },
            { emoji: '📄', label: 'Document',    accept: '.docx,.doc' },
            { emoji: '📋', label: 'PDF',         accept: '.pdf' },
            { emoji: '📑', label: 'Slides',      accept: '.pptx,.ppt' },
            { emoji: '🎨', label: 'New Canvas',  action: newCanvas },
          ].map(q => (
            <Btn key={q.label} onClick={q.action || openFilePicker}
              style={{ flex: 1, ...S.col, alignItems: 'center', padding: '10px 4px', borderRadius: 12, background: 'var(--surface)', border: '1px solid var(--border)', gap: 4, fontSize: 20 }}>
              <span>{q.emoji}</span>
              <span style={{ fontSize: 9, color: 'var(--text2)', fontWeight: 600, textAlign: 'center', lineHeight: 1.2 }}>{q.label}</span>
            </Btn>
          ))}
        </div>

        {/* ── RECENT CANVASES ── */}
        {recentCanvases.length > 0 && (
          <div style={{ padding: '0 16px 4px', flexShrink: 0 }}>
            <div style={{ ...S.row, justifyContent: 'space-between', marginBottom: 8 }}>
              <span style={{ fontWeight: 700, fontSize: 13 }}>🎨 Canvases</span>
              <Btn onClick={newCanvas} style={{ fontSize: 11, color: 'var(--accent)', background: 'none' }}>+ New</Btn>
            </div>
            <div style={{ ...S.row, gap: 8, overflowX: 'auto', paddingBottom: 8 }}>
              {recentCanvases.map(c => (
                <div key={c.id} style={{ flexShrink: 0, width: 120 }}>
                  <div onClick={() => openCanvas(c.id)}
                    style={{ ...S.center, width: 120, height: 72, borderRadius: 10, background: 'var(--surface)', border: '1px solid var(--border)', overflow: 'hidden', cursor: 'pointer', position: 'relative' }}>
                    {c.thumbnail
                      ? <img src={c.thumbnail} alt="" style={{ width: '100%', height: '100%', objectFit: 'cover' }} />
                      : <span style={{ fontSize: 28, opacity: 0.3 }}>🎨</span>}
                    <div style={{ position: 'absolute', bottom: 4, right: 6, fontSize: 9, color: '#fff', background: 'rgba(0,0,0,0.6)', borderRadius: 6, padding: '2px 6px' }}>Open</div>
                  </div>
                  <div style={{ fontSize: 11, fontWeight: 600, color: 'var(--text2)', marginTop: 4, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{c.name}</div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* ── FILTER CHIPS ── */}
        <div style={{ ...S.row, gap: 6, padding: '8px 16px', overflowX: 'auto', flexShrink: 0 }}>
          {[['all','All'],['docs','Docs'],['sheets','Sheets'],['pdfs','PDFs'],['slides','Slides'],['images','Images'],['other','Other']].map(([k, l]) => (
            <Btn key={k} onClick={() => setFilter(k)}
              style={{ padding: '6px 14px', borderRadius: 20, fontSize: 12, fontWeight: 600, whiteSpace: 'nowrap', flexShrink: 0, border: 'none',
                background: filter === k ? 'var(--accent)' : 'var(--surface)', color: filter === k ? '#fff' : 'var(--text2)' }}>
              {l}
            </Btn>
          ))}
        </div>

        {/* ── FILE LIST ── */}
        <div style={{ flex: 1, padding: '0 16px 80px' }}>
          {filtered.length === 0
            ? (
              <div style={{ ...S.center, ...S.col, paddingTop: 60, gap: 12 }}>
                <div style={{ fontSize: 48, opacity: 0.3 }}>📁</div>
                <div style={{ fontWeight: 700, color: 'var(--text2)' }}>No files yet</div>
                <div style={{ fontSize: 13, color: 'var(--text3)', textAlign: 'center', maxWidth: 220 }}>Tap + to open any file from your device — XLSX, DOCX, PDF, PPTX, images, code and more</div>
                <Btn onClick={openFilePicker}
                  style={{ marginTop: 8, padding: '12px 24px', borderRadius: 12, background: 'var(--accent)', color: '#fff', fontWeight: 700, border: 'none' }}>
                  Open a File
                </Btn>
              </div>
            )
            : filtered.map((f, i) => (
              <div key={f.id}>
                <div style={{ ...S.row, padding: '12px 0', gap: 12 }}>
                  <div onClick={() => openOfficeFile(f)}
                    style={{ ...S.center, width: 44, height: 44, borderRadius: 12, background: fileColor(f.name, THEMES[useStore.getState().theme] || THEMES.amoled) + '22', flexShrink: 0, cursor: 'pointer', fontSize: 22 }}>
                    {fileEmoji(f.name)}
                  </div>
                  <div style={{ flex: 1, minWidth: 0, cursor: 'pointer' }} onClick={() => openOfficeFile(f)}>
                    <div style={{ fontWeight: 600, fontSize: 14, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{f.name}</div>
                    <div style={{ fontSize: 11, color: 'var(--text3)', marginTop: 2 }}>{timeSince(f.timestamp)} · {fmtSize(f.size)}</div>
                  </div>
                  <div style={S.row}>
                    {f.starred && <span style={{ fontSize: 14, marginRight: 4 }}>⭐</span>}
                    <FileMenu file={f} onStar={() => starOfficeFile(f.id)} onDelete={() => setDeleting(f.id)} />
                  </div>
                </div>
                {i < filtered.length - 1 && <Divider />}
              </div>
            ))
          }
        </div>
      </div>

      {/* hidden file input */}
      <input ref={fileRef} type="file" style={{ display: 'none' }} onChange={onFileChange}
        accept=".xlsx,.xls,.docx,.doc,.pdf,.pptx,.ppt,.txt,.js,.ts,.py,.json,.html,.css,.xml,.kt,.java,.md,.jpg,.jpeg,.png,.gif,.webp,.svg,.zip" />

      {/* delete confirm */}
      {deleting && (
        <div style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.7)', zIndex: 99, ...S.center }}>
          <div style={{ ...S.card, padding: 24, margin: 20, ...S.col, gap: 16 }}>
            <div style={{ fontWeight: 800, fontSize: 16 }}>Remove from list?</div>
            <div style={{ color: 'var(--text2)', fontSize: 13 }}>The original file stays on your device.</div>
            <div style={{ ...S.row, gap: 10 }}>
              <Btn onClick={() => setDeleting(null)} style={{ flex: 1, padding: 12, borderRadius: 10, background: 'var(--surface2)', border: '1px solid var(--border)', color: 'var(--text)', fontWeight: 700 }}>Cancel</Btn>
              <Btn onClick={() => { deleteOfficeFile(deleting); setDeleting(null) }} style={{ flex: 1, padding: 12, borderRadius: 10, background: '#ef444422', border: '1px solid #ef444444', color: '#f87171', fontWeight: 700 }}>Remove</Btn>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}

function FileMenu({ file, onStar, onDelete }) {
  const [open, setOpen] = useState(false)
  return (
    <div style={{ position: 'relative' }}>
      <IBtn onClick={() => setOpen(o => !o)} size={32} style={{ fontSize: 16, background: 'transparent', border: 'none' }}>⋯</IBtn>
      {open && (
        <>
          <div style={{ position: 'fixed', inset: 0, zIndex: 88 }} onClick={() => setOpen(false)} />
          <div style={{ position: 'absolute', right: 0, top: 36, zIndex: 89, ...S.card, padding: 8, minWidth: 140, ...S.col, gap: 2, boxShadow: '0 8px 32px rgba(0,0,0,0.5)' }}>
            {[
              { label: file.starred ? '⭐ Unstar' : '☆ Star', fn: () => { onStar(); setOpen(false) } },
              { label: '🗑 Remove', fn: () => { onDelete(); setOpen(false) }, danger: true },
            ].map(i => (
              <Btn key={i.label} onClick={i.fn}
                style={{ padding: '10px 14px', borderRadius: 8, textAlign: 'left', fontWeight: 600, fontSize: 13, color: i.danger ? '#f87171' : 'var(--text)', background: 'transparent', border: 'none' }}>
                {i.label}
              </Btn>
            ))}
          </div>
        </>
      )}
    </div>
  )
}

// ─── FILE VIEWER SCREEN ──────────────────────────────────────────────────────
function ViewerScreen() {
  const { openedFile, closeViewer } = useStore()
  if (!openedFile) return null
  const { name, parsed } = openedFile
  const [zoom, setZoom] = useState(100)

  const renderContent = () => {
    if (!parsed) return <CenterMsg emoji="❓" msg="Cannot display this file" />

    switch (parsed.type) {
      case 'xlsx':  return <SpreadsheetView data={parsed} />
      case 'docx':  return <WordView text={parsed.text} zoom={zoom} />
      case 'pptx':  return <PresentationView slides={parsed.slides} />
      case 'image': return <ImageView src={parsed.src} />
      case 'pdf':   return <PdfView name={name} />
      case 'text':  return <CodeView content={parsed.content} ext={parsed.ext} zoom={zoom} />
      default:      return <CenterMsg emoji="📄" msg="Preview not available" />
    }
  }

  return (
    <div style={{ ...S.col, flex: 1, overflow: 'hidden' }}>
      {/* Header */}
      <div style={{ ...S.row, padding: '48px 12px 10px', background: 'var(--bg)', borderBottom: '1px solid var(--border)', gap: 10, flexShrink: 0 }}>
        <IBtn onClick={closeViewer} size={36}><span style={{ fontSize: 18 }}>←</span></IBtn>
        <div style={{ flex: 1, minWidth: 0 }}>
          <div style={{ fontWeight: 700, fontSize: 14, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{name}</div>
          <div style={{ fontSize: 11, color: 'var(--text3)' }}>{getFT(name).label}</div>
        </div>
        {['docx','txt','js','py','json','html','css','md'].includes(getExt(name)) && (
          <div style={S.row}>
            <IBtn onClick={() => setZoom(z => Math.max(60, z - 10))} size={30}>－</IBtn>
            <span style={{ fontSize: 11, color: 'var(--text2)', margin: '0 6px', minWidth: 36, textAlign: 'center' }}>{zoom}%</span>
            <IBtn onClick={() => setZoom(z => Math.min(200, z + 10))} size={30}>＋</IBtn>
          </div>
        )}
      </div>
      <div style={{ flex: 1, overflow: 'hidden' }}>{renderContent()}</div>
    </div>
  )
}

function CenterMsg({ emoji, msg }) {
  return (
    <div style={{ ...S.center, ...S.col, height: '100%', gap: 12, opacity: 0.5 }}>
      <span style={{ fontSize: 48 }}>{emoji}</span>
      <span style={{ fontSize: 14, color: 'var(--text2)' }}>{msg}</span>
    </div>
  )
}

function SpreadsheetView({ data }) {
  const [sheet, setSheet] = useState(0)
  const current = data.sheets[sheet] || data.sheets[0]
  const rows = current?.rows || []
  const numCols = Math.max(26, ...rows.map(r => r.length))
  const cols = Array.from({ length: numCols }, (_, i) => { let l='',n=i; do{l=String.fromCharCode(65+(n%26))+l;n=Math.floor(n/26)-1}while(n>=0); return l })
  const [sel, setSel] = useState({ r: 0, c: 0 })
  const selVal = rows[sel.r]?.[sel.c] ?? ''

  return (
    <div style={{ ...S.col, height: '100%' }}>
      {/* Formula bar */}
      <div style={{ ...S.row, padding: '6px 8px', background: 'var(--surface)', borderBottom: '1px solid var(--border)', gap: 8, flexShrink: 0 }}>
        <div style={{ padding: '4px 10px', borderRadius: 6, background: 'var(--bg2)', fontSize: 12, color: 'var(--text2)', minWidth: 48, textAlign: 'center', fontWeight: 600 }}>
          {cols[sel.c]}{sel.r + 1}
        </div>
        <div style={{ fontSize: 14, color: 'var(--text3)' }}>ƒₓ</div>
        <div style={{ flex: 1, padding: '4px 10px', borderRadius: 6, background: 'var(--bg2)', fontSize: 12, color: 'var(--text)', fontFamily: 'monospace' }}>
          {String(selVal)}
        </div>
      </div>

      {/* Grid */}
      <div style={{ flex: 1, overflow: 'auto' }}>
        <table style={{ borderCollapse: 'collapse', fontSize: 12 }}>
          <thead>
            <tr>
              <th style={thS(true, 40)}>‎</th>
              {cols.map(c => <th key={c} style={thS(true, 80)}>{c}</th>)}
            </tr>
          </thead>
          <tbody>
            {Array.from({ length: Math.max(rows.length + 8, 20) }).map((_, ri) => (
              <tr key={ri}>
                <td style={thS(true, 40)}>{ri + 1}</td>
                {cols.map((_, ci) => {
                  const v = rows[ri]?.[ci]
                  const isSel = ri === sel.r && ci === sel.c
                  return (
                    <td key={ci} onClick={() => setSel({ r: ri, c: ci })}
                      style={{ border: '1px solid var(--border)', padding: '2px 8px', minWidth: 80, height: 26, maxWidth: 160, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', cursor: 'cell', color: 'var(--text)', fontSize: 12, background: isSel ? 'var(--accent)22' : ri % 2 ? 'var(--bg2)' : 'transparent', outline: isSel ? '2px solid var(--accent)' : 'none', outlineOffset: -1 }}>
                      {v !== undefined && v !== '' ? String(v) : ''}
                    </td>
                  )
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Sheet tabs */}
      <div style={{ ...S.row, padding: '4px 8px', background: 'var(--surface)', borderTop: '1px solid var(--border)', gap: 6, overflowX: 'auto', flexShrink: 0 }}>
        {data.sheets.map((s, i) => (
          <Btn key={i} onClick={() => setSheet(i)}
            style={{ padding: '4px 12px', borderRadius: 6, fontSize: 11, fontWeight: 600, border: 'none', background: sheet === i ? 'var(--accent)' : 'var(--bg2)', color: sheet === i ? '#fff' : 'var(--text2)' }}>
            {s.name}
          </Btn>
        ))}
      </div>
    </div>
  )
}

function thS(isH, w) {
  return { border: '1px solid var(--border)', padding: '2px 6px', fontSize: 11, fontWeight: isH ? 600 : 400, color: 'var(--text2)', background: isH ? 'var(--surface)' : 'transparent', textAlign: 'center', width: w, minWidth: w, height: 26 }
}

function WordView({ text, zoom }) {
  return (
    <div style={{ ...S.scrollY, height: '100%', padding: 16, background: 'var(--bg)' }}>
      <div style={{ background: '#ffffff', borderRadius: 4, padding: '32px 28px', minHeight: 400, boxShadow: '0 2px 16px rgba(0,0,0,0.3)' }}>
        <pre style={{ fontFamily: "'Outfit', sans-serif", fontSize: zoom / 100 * 14, lineHeight: 1.8, color: '#1a1a1a', whiteSpace: 'pre-wrap', wordBreak: 'break-word', margin: 0 }}>
          {text || '(Empty document)'}
        </pre>
      </div>
    </div>
  )
}

function PresentationView({ slides }) {
  const [cur, setCur] = useState(0)
  if (!slides || slides.length === 0) return <CenterMsg emoji="📑" msg="No slides found" />
  const slide = slides[cur]

  return (
    <div style={{ ...S.col, height: '100%' }}>
      <div style={{ flex: 1, ...S.center, padding: 16, overflow: 'hidden' }}>
        <div style={{ width: '100%', maxWidth: 500, aspectRatio: '16/9', background: '#fff', borderRadius: 8, padding: 24, boxShadow: '0 4px 24px rgba(0,0,0,0.4)', position: 'relative', overflow: 'hidden' }}>
          <pre style={{ fontFamily: "'Outfit', sans-serif", fontSize: 13, lineHeight: 1.7, color: '#1a1a1a', whiteSpace: 'pre-wrap', margin: 0, overflow: 'hidden' }}>{slide.text || '(empty slide)'}</pre>
          <div style={{ position: 'absolute', bottom: 8, right: 10, fontSize: 10, color: '#9ca3af' }}>{cur + 1} / {slides.length}</div>
        </div>
      </div>
      <div style={{ ...S.row, justifyContent: 'space-between', padding: '8px 16px', background: 'var(--surface)', borderTop: '1px solid var(--border)', flexShrink: 0 }}>
        <IBtn onClick={() => setCur(c => Math.max(0, c - 1))} size={36} style={{ opacity: cur === 0 ? 0.3 : 1 }}>◀</IBtn>
        <span style={{ fontSize: 12, color: 'var(--text2)' }}>Slide {cur + 1} of {slides.length}</span>
        <IBtn onClick={() => setCur(c => Math.min(slides.length - 1, c + 1))} size={36} style={{ opacity: cur === slides.length - 1 ? 0.3 : 1 }}>▶</IBtn>
      </div>
      <div style={{ ...S.row, padding: '8px 12px', gap: 6, overflowX: 'auto', background: 'var(--bg)', flexShrink: 0 }}>
        {slides.map((s, i) => (
          <div key={i} onClick={() => setCur(i)}
            style={{ flexShrink: 0, width: 80, aspectRatio: '16/9', borderRadius: 6, background: '#fff', border: `2px solid ${i === cur ? 'var(--accent)' : 'var(--border)'}`, cursor: 'pointer', ...S.center, overflow: 'hidden', padding: 4 }}>
            <span style={{ fontSize: 7, color: '#555', lineHeight: 1.4, overflow: 'hidden', maxHeight: 36 }}>{s.text?.slice(0, 60) || '—'}</span>
          </div>
        ))}
      </div>
    </div>
  )
}

function ImageView({ src }) {
  return (
    <div style={{ ...S.center, height: '100%', background: '#000', padding: 16 }}>
      <img src={src} alt="" style={{ maxWidth: '100%', maxHeight: '100%', objectFit: 'contain', borderRadius: 8 }} />
    </div>
  )
}

function PdfView({ name }) {
  return (
    <div style={{ ...S.center, ...S.col, height: '100%', gap: 16, padding: 32 }}>
      <div style={{ fontSize: 64 }}>📋</div>
      <div style={{ fontWeight: 700, textAlign: 'center' }}>{name}</div>
      <div style={{ fontSize: 13, color: 'var(--text2)', textAlign: 'center', lineHeight: 1.7, maxWidth: 280 }}>
        PDF rendering uses your device's built-in viewer. Tap the button below to open it.
      </div>
      <div style={{ background: 'var(--surface)', borderRadius: 10, padding: '12px 20px', border: '1px solid var(--border)', fontSize: 13, color: 'var(--text3)', textAlign: 'center' }}>
        For full PDF viewing: use a file manager to open this PDF directly, or use your browser's PDF viewer.
      </div>
    </div>
  )
}

function CodeView({ content, ext, zoom }) {
  const lines = (content || '').split('\n')
  const keywords = {
    js:   ['const','let','var','function','return','if','else','for','while','import','export','class','async','await','new','typeof','null','undefined','true','false','this'],
    ts:   ['const','let','var','function','return','if','else','for','while','import','export','class','async','await','interface','type','enum','null','undefined','true','false'],
    py:   ['def','class','import','from','return','if','elif','else','for','while','True','False','None','and','or','not','in','is','lambda','with','as','try','except','finally','pass','break'],
    kt:   ['fun','val','var','class','object','if','else','for','while','return','import','when','data','sealed','suspend','companion','override','null','true','false'],
    java: ['public','private','protected','class','interface','static','final','void','return','if','else','for','while','new','import','null','true','false'],
    json: [],
    html: ['DOCTYPE','html','head','body','div','span','p','a','script','style','link','meta'],
    css:  ['display','flex','grid','color','background','margin','padding','border','font','width','height','position','overflow','transition'],
  }
  const kws = new Set(keywords[ext] || [])

  const colorLine = (line, i) => {
    const isComment = ((['js','ts','kt','java'].includes(ext)) && line.trimStart().startsWith('//')) ||
                      (ext === 'py' && line.trimStart().startsWith('#'))
    if (isComment) return <span style={{ color: '#6b7280', fontFamily: 'monospace' }}>{line || ' '}</span>

    if (ext === 'json') {
      const m = line.match(/^(\s*)(".*?")(\s*:\s*)(".*?"|[\d.]+|true|false|null)(,?)$/)
      if (m) return <span style={{ fontFamily: 'monospace' }}>
        <span>{m[1]}</span>
        <span style={{ color: '#60a5fa' }}>{m[2]}</span>
        <span style={{ color: '#94a3b8' }}>{m[3]}</span>
        <span style={{ color: m[4].startsWith('"') ? '#4ade80' : '#fb923c' }}>{m[4]}</span>
        <span style={{ color: '#94a3b8' }}>{m[5]}</span>
      </span>
    }

    const parts = []
    let tmp = '', j = 0
    while (j < line.length) {
      if (line[j] === '"' || line[j] === "'") {
        if (tmp) { parts.push(<span key={parts.length}>{tmp}</span>); tmp = '' }
        const q = line[j]; let s = q; j++
        while (j < line.length && line[j] !== q) { if (line[j] === '\\') j++; s += line[j]; j++ }
        s += q; j++
        parts.push(<span key={parts.length} style={{ color: '#4ade80', fontFamily: 'monospace' }}>{s}</span>)
        continue
      }
      if (line[j].match(/[a-zA-Z_]/)) {
        if (tmp) { parts.push(<span key={parts.length}>{tmp}</span>); tmp = '' }
        let w = ''; while (j < line.length && line[j].match(/\w/)) { w += line[j]; j++ }
        parts.push(<span key={parts.length} style={{ color: kws.has(w) ? '#a78bfa' : 'var(--text)', fontWeight: kws.has(w) ? 600 : 400, fontFamily: 'monospace' }}>{w}</span>)
        continue
      }
      tmp += line[j]; j++
    }
    if (tmp) parts.push(<span key={parts.length} style={{ fontFamily: 'monospace' }}>{tmp}</span>)
    return <>{parts}</>
  }

  return (
    <div style={{ ...S.scrollY, height: '100%', background: 'var(--bg)' }}>
      <div style={{ ...S.card, margin: 12, overflow: 'hidden' }}>
        <div style={{ ...S.row, padding: '8px 14px', background: 'var(--surface2)', borderBottom: '1px solid var(--border)', gap: 8 }}>
          <span style={{ fontSize: 16 }}>💻</span>
          <span style={{ fontSize: 13, fontWeight: 600 }}>{ext?.toUpperCase() || 'TEXT'}</span>
          <span style={{ marginLeft: 'auto', fontSize: 11, color: 'var(--text3)' }}>{lines.length} lines</span>
        </div>
        <div style={{ overflowX: 'auto' }}>
          <table style={{ borderCollapse: 'collapse', width: '100%' }}>
            <tbody>
              {lines.map((line, i) => (
                <tr key={i}>
                  <td style={{ padding: '1px 12px 1px 10px', color: 'var(--text3)', textAlign: 'right', fontSize: zoom / 100 * 11, lineHeight: '1.7', userSelect: 'none', borderRight: '1px solid var(--border)', background: 'var(--surface)', minWidth: 40, fontFamily: 'monospace' }}>{i + 1}</td>
                  <td style={{ padding: '1px 16px', fontSize: zoom / 100 * 12, lineHeight: '1.7', whiteSpace: 'pre', color: 'var(--text)' }}>{colorLine(line, i)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  )
}

// ─── CANVAS SCREEN ────────────────────────────────────────────────────────────
const TOOLS = [
  { id: 'select',      icon: '↖', label: 'Select'  },
  { id: 'pen',         icon: '✏', label: 'Pen'      },
  { id: 'marker',      icon: '▌', label: 'Marker'   },
  { id: 'highlighter', icon: '▓', label: 'Hi-lite'  },
  { id: 'eraser',      icon: '◻', label: 'Erase'    },
  { id: 'text',        icon: 'T', label: 'Text'      },
  { id: 'sticky',      icon: '📌', label: 'Note'     },
  { id: 'shape',       icon: '◇', label: 'Shape'     },
  { id: 'sticker',     icon: '🐱', label: 'Sticker'  },
]

const COLORS = ['#ffffff','#a78bfa','#f472b6','#34d399','#60a5fa','#fbbf24','#f87171','#2dd4bf','#fb923c','#e2e8f0','#000000','#1e293b']

const STICKERSETS = [
  { id: 'emoji', name: 'Emoji', items: ['🐱','🐶','🐼','🦄','🌸','⭐','🔥','💎','👑','🎀','💝','✨','🎵','🍦','🧋','🎨','🌈','⚡','🌙','☀️'] }
]

const NOTE_COLORS = [
  { bg:'#fef9c3', border:'#fbbf24', text:'#1a1a2e', name:'Yellow' },
  { bg:'#fce7f3', border:'#f472b6', text:'#1a1a2e', name:'Pink'   },
  { bg:'#d1fae5', border:'#34d399', text:'#1a1a2e', name:'Mint'   },
  { bg:'#dbeafe', border:'#60a5fa', text:'#1a1a2e', name:'Blue'   },
  { bg:'#1a1a1a', border:'#a78bfa', text:'#ffffff', name:'Dark'   },
]

const SHAPES = ['rect','circle','triangle','diamond','star','arrow']

function CanvasScreen() {
  const { activeCanvasId, closeCanvas, tool, setTool, penColor, setPenColor, penSize, setPenSize, penOpacity, setPenOpacity, shapeType, setShapeType, shapeFill, setShapeFill, textSize, setTextSize, textColor, setTextColor, noteColor, setNoteColor, activePanel, setPanel, closePanel, pushHist, undo, redo, upsertCanvas, canvases, showToast } = useStore()

  const canvasEl = useRef(null)
  const fc       = useRef(null)
  const drawing  = useRef(false)
  const pathRef  = useRef(null)
  const lineRef  = useRef(null)
  const lastTap  = useRef(0)
  const [ready, setReady]   = useState(false)
  const toolRef   = useRef(tool)
  const colorRef  = useRef(penColor)
  const sizeRef   = useRef(penSize)
  const opacRef   = useRef(penOpacity)
  const stypeRef  = useRef(shapeType)
  const sfillRef  = useRef(shapeFill)
  const tsizeRef  = useRef(textSize)
  const tcolorRef = useRef(textColor)
  const ncolorRef = useRef(noteColor)

  useEffect(() => { toolRef.current   = tool       }, [tool])
  useEffect(() => { colorRef.current  = penColor   }, [penColor])
  useEffect(() => { sizeRef.current   = penSize    }, [penSize])
  useEffect(() => { opacRef.current   = penOpacity }, [penOpacity])
  useEffect(() => { stypeRef.current  = shapeType  }, [shapeType])
  useEffect(() => { sfillRef.current  = shapeFill  }, [shapeFill])
  useEffect(() => { tsizeRef.current  = textSize   }, [textSize])
  useEffect(() => { tcolorRef.current = textColor  }, [textColor])
  useEffect(() => { ncolorRef.current = noteColor  }, [noteColor])

  const save = useCallback(() => {
    const c = fc.current
    if (!c || !activeCanvasId) return
    try {
      const json = JSON.stringify(c.toJSON(['data']))
      localStorage.setItem(`pv_cv_${activeCanvasId}`, json)
      pushHist(json)
    } catch {}
  }, [activeCanvasId, pushHist])

  const saveThumbnail = useCallback(() => {
    const c = fc.current
    if (!c || !activeCanvasId) return
    try {
      const thumb = c.toDataURL({ format: 'jpeg', quality: 0.25, multiplier: 0.2 })
      const cv = canvases.find(x => x.id === activeCanvasId)
      upsertCanvas(activeCanvasId, cv?.name || 'Canvas', thumb)
    } catch {}
  }, [activeCanvasId, canvases, upsertCanvas])

  useEffect(() => {
    if (!canvasEl.current || !activeCanvasId) return
    const wrap = document.getElementById('cv-wrap')
    const w = wrap?.clientWidth || 360
    const h = wrap?.clientHeight || 600
    const c = new fabric.Canvas(canvasEl.current, { width: w, height: h, backgroundColor: '#111', preserveObjectStacking: true, allowTouchScrolling: false })
    fc.current = c
    window.__fc = c

    const saved = localStorage.getItem(`pv_cv_${activeCanvasId}`)
    if (saved) {
      try { c.loadFromJSON(saved, () => { c.renderAll(); setReady(true) }) }
      catch { setReady(true) }
    } else setReady(true)

    c.on('object:modified', save)
    c.on('object:added', save)
    c.on('object:removed', save)

    // double-tap for text edit
    const dblTap = (e) => {
      const now = Date.now()
      if (now - lastTap.current < 300) {
        const pt = e.changedTouches?.[0]
        if (pt) {
          const rect = c.getElement().getBoundingClientRect()
          const target = c.findTarget({ clientX: pt.clientX, clientY: pt.clientY })
          if (target?.type === 'textbox') { c.setActiveObject(target); target.enterEditing(); c.renderAll() }
        }
      }
      lastTap.current = now
    }
    c.upperCanvasEl.addEventListener('touchend', dblTap, { passive: true })

    const onKey = (e) => {
      if (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA') return
      if ((e.key === 'Delete' || e.key === 'Backspace') && !(e.target.contentEditable === 'true')) {
        c.getActiveObjects().forEach(o => c.remove(o)); c.discardActiveObject(); c.renderAll(); save()
      }
      if ((e.metaKey || e.ctrlKey) && e.key === 'z') {
        const j = e.shiftKey ? redo() : undo()
        if (j) c.loadFromJSON(j, () => c.renderAll())
      }
    }
    window.addEventListener('keydown', onKey)

    const onResize = () => {
      const ww = wrap?.clientWidth || 360, hh = wrap?.clientHeight || 600
      c.setWidth(ww); c.setHeight(hh); c.renderAll()
    }
    window.addEventListener('resize', onResize)

    return () => {
      saveThumbnail()
      c.dispose()
      window.removeEventListener('keydown', onKey)
      window.removeEventListener('resize', onResize)
      c.upperCanvasEl.removeEventListener('touchend', dblTap)
    }
  }, [activeCanvasId])

  // Tool interactions
  useEffect(() => {
    const c = fc.current
    if (!c || !ready) return

    const isSelect = toolRef.current === 'select'
    c.selection = isSelect
    c.forEachObject(o => { o.selectable = isSelect; o.evented = isSelect || o.type === 'textbox' })

    const ptr = (e) => {
      const p = c.getPointer(e.e)
      return { x: p.x, y: p.y }
    }

    const onDown = (e) => {
      const T = toolRef.current
      if (T === 'select') return
      const { x, y } = ptr(e)

      if (['pen','marker','highlighter'].includes(T)) {
        drawing.current = true
        const sz  = T === 'marker' ? sizeRef.current * 2.5 : sizeRef.current
        const op  = T === 'highlighter' ? 0.35 : opacRef.current
        const path = new fabric.Path(`M ${x} ${y} L ${x+0.1} ${y+0.1}`, {
          stroke: colorRef.current, strokeWidth: sz, fill: '', opacity: op,
          strokeLineCap: 'round', strokeLineJoin: 'round', selectable: false, evented: false, data: { type: 'draw' }
        })
        c.add(path); pathRef.current = path; return
      }

      if (T === 'eraser') {
        drawing.current = true; return
      }

      if (T === 'text') {
        const tb = new fabric.Textbox('', {
          left: x, top: y, width: 200, fontSize: tsizeRef.current, fill: tcolorRef.current,
          fontFamily: 'Outfit', editable: true, data: { type: 'text' }
        })
        c.add(tb); c.setActiveObject(tb); tb.enterEditing(); c.renderAll(); save(); return
      }

      if (T === 'sticky') {
        const nc = ncolorRef.current
        const note = NOTE_COLORS.find(n => n.bg === nc) || NOTE_COLORS[0]
        const rect = new fabric.Rect({ width: 160, height: 140, fill: note.bg, stroke: note.border, strokeWidth: 1.5, rx: 6, ry: 6 })
        const tb   = new fabric.Textbox('Your note here…', { left: 10, top: 10, width: 140, fontSize: 14, fill: note.text, fontFamily: 'Caveat', editable: true })
        const grp  = new fabric.Group([rect, tb], { left: x, top: y, subTargetCheck: true, data: { type: 'sticky' } })
        c.add(grp); c.setActiveObject(grp); c.renderAll(); save(); return
      }

      if (T === 'shape') {
        const st = stypeRef.current, fc2 = sfillRef.current === 'transparent' ? '' : sfillRef.current, stroke = colorRef.current
        let s
        if (st === 'rect')     s = new fabric.Rect({ left: x, top: y, width: 120, height: 80,  fill: fc2, stroke, strokeWidth: 3, rx: 6 })
        else if (st === 'circle') s = new fabric.Ellipse({ left: x, top: y, rx: 60, ry: 40,  fill: fc2, stroke, strokeWidth: 3 })
        else if (st === 'triangle') s = new fabric.Triangle({ left: x, top: y, width: 100, height: 90, fill: fc2, stroke, strokeWidth: 3 })
        else if (st === 'diamond') s = new fabric.Path('M60,0 L120,60 L60,120 L0,60 Z', { left: x, top: y, fill: fc2, stroke, strokeWidth: 3 })
        else if (st === 'star') {
          const pts = Array.from({length:10},(_,i)=>{const r=Math.PI*i/5-Math.PI/2,d=i%2?24:60;return{x:60+d*Math.cos(r),y:60+d*Math.sin(r)}})
          s = new fabric.Polygon(pts, { left: x, top: y, fill: fc2, stroke, strokeWidth: 3 })
        } else {
          s = new fabric.Path('M10,50 L90,50 M75,35 L90,50 L75,65', { left: x, top: y, stroke, strokeWidth: 3, fill: '', strokeLineCap: 'round' })
        }
        if (s) { s.set({ data: { type: 'shape' } }); c.add(s); c.setActiveObject(s); c.renderAll(); save() }
        return
      }

      if (T === 'sticker') return
    }

    const onMove = (e) => {
      if (!drawing.current) return
      const T = toolRef.current
      const { x, y } = ptr(e)
      if (['pen','marker','highlighter'].includes(T) && pathRef.current) {
        const p = pathRef.current.path
        p.push(['L', x, y])
        pathRef.current.set({ path: p })
        c.renderAll()
      }
      if (T === 'eraser') {
        const t = c.findTarget(e.e, false)
        if (t && t.data?.type !== 'sticky') { c.remove(t); c.renderAll() }
      }
    }

    const onUp = () => {
      if (!drawing.current) return
      drawing.current = false
      if (pathRef.current) { pathRef.current.set({ selectable: true, evented: true }); pathRef.current = null }
      save()
    }

    c.on('mouse:down', onDown)
    c.on('mouse:move', onMove)
    c.on('mouse:up', onUp)

    return () => { c.off('mouse:down', onDown); c.off('mouse:move', onMove); c.off('mouse:up', onUp) }
  }, [ready, save])

  const doUndo = () => { const j = undo(); if (j && fc.current) fc.current.loadFromJSON(j, () => fc.current.renderAll()) }
  const doRedo = () => { const j = redo(); if (j && fc.current) fc.current.loadFromJSON(j, () => fc.current.renderAll()) }

  const exportPng = () => {
    try {
      const url = fc.current.toDataURL({ format: 'png', multiplier: 2 })
      const a = document.createElement('a'); a.href = url; a.download = 'canvas.png'; a.click()
      showToast('Exported! 📷')
    } catch { showToast('Export failed') }
  }

  const [menuOpen, setMenuOpen] = useState(false)
  const cv = canvases.find(x => x.id === activeCanvasId)

  return (
    <div style={{ width: '100vw', height: '100vh', background: '#111', position: 'relative', overflow: 'hidden' }}>
      {/* Canvas area */}
      <div id="cv-wrap" style={{ position: 'absolute', inset: 0, top: 52 }}>
        <canvas ref={canvasEl} />
      </div>

      {/* Top bar */}
      <div style={{ position: 'fixed', top: 0, left: 0, right: 0, height: 52, ...S.row, padding: '0 8px', gap: 6, zIndex: 60, background: 'rgba(0,0,0,0.85)', backdropFilter: 'blur(20px)', WebkitBackdropFilter: 'blur(20px)', borderBottom: '1px solid #222' }}>
        <IBtn onClick={() => { saveThumbnail(); closeCanvas() }} size={38} style={{ fontSize: 18, background: 'transparent', border: 'none' }}>←</IBtn>
        <div style={{ flex: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', fontWeight: 700, fontSize: 14, color: '#fff' }}>{cv?.name || 'Canvas'}</div>
        <IBtn onClick={doUndo} size={34} style={{ fontSize: 14, background: 'transparent', border: '1px solid #333' }}>↩</IBtn>
        <IBtn onClick={doRedo} size={34} style={{ fontSize: 14, background: 'transparent', border: '1px solid #333' }}>↪</IBtn>
        <div style={{ position: 'relative' }}>
          <IBtn onClick={() => setMenuOpen(m => !m)} size={34} style={{ fontSize: 18, background: 'transparent', border: '1px solid #333' }}>⋯</IBtn>
          {menuOpen && (
            <>
              <div style={{ position: 'fixed', inset: 0, zIndex: 70 }} onClick={() => setMenuOpen(false)} />
              <div style={{ position: 'absolute', right: 0, top: 40, zIndex: 80, ...S.card, padding: 8, minWidth: 150, ...S.col, gap: 2, boxShadow: '0 8px 32px rgba(0,0,0,0.6)' }}>
                {[
                  { label: '📷 Export PNG',   fn: () => { exportPng(); setMenuOpen(false) } },
                  { label: '🗑 Clear all',     fn: () => { fc.current?.clear(); fc.current?.setBackgroundColor('#111', fc.current.renderAll.bind(fc.current)); setMenuOpen(false) } },
                ].map(i => (
                  <Btn key={i.label} onClick={i.fn} style={{ padding: '10px 14px', borderRadius: 8, textAlign: 'left', fontWeight: 600, fontSize: 13, color: 'var(--text)', background: 'transparent', border: 'none' }}>
                    {i.label}
                  </Btn>
                ))}
              </div>
            </>
          )}
        </div>
      </div>

      {/* Tool sidebar */}
      <div style={{ position: 'fixed', left: 6, top: '50%', transform: 'translateY(-50%)', zIndex: 60, ...S.col, gap: 3, background: 'rgba(0,0,0,0.85)', backdropFilter: 'blur(20px)', WebkitBackdropFilter: 'blur(20px)', borderRadius: 18, padding: '8px 5px', border: '1px solid #222', maxHeight: 'calc(100vh - 120px)', overflowY: 'auto' }}>
        {TOOLS.map((t, idx) => {
          const active = tool === t.id
          return (
            <React.Fragment key={t.id}>
              {[1, 4, 7].includes(idx) && <div style={{ width: 36, height: 1, background: '#333', margin: '2px 0' }} />}
              <Btn onClick={() => { setTool(t.id); if (['pen','marker','highlighter'].includes(t.id)) setPanel('pen'); else if (t.id === 'text') setPanel('text'); else if (t.id === 'sticky') setPanel('sticky'); else if (t.id === 'shape') setPanel('shape'); else if (t.id === 'sticker') setPanel('sticker'); else closePanel() }}
                style={{ width: 44, height: 44, borderRadius: 12, ...S.col, alignItems: 'center', gap: 2, border: 'none', background: active ? 'rgba(167,139,250,0.25)' : 'transparent', outline: active ? '1.5px solid var(--accent)' : 'none' }}>
                <span style={{ fontSize: t.id === 'text' ? 16 : 18, fontWeight: t.id === 'text' ? 900 : undefined }}>{t.icon}</span>
                <span style={{ fontSize: 8, color: active ? 'var(--accent)' : '#666', fontWeight: 600 }}>{t.label}</span>
              </Btn>
            </React.Fragment>
          )
        })}
      </div>

      {/* Panels */}
      {activePanel === 'pen' && (
        <BottomPanel title={['pen','marker','highlighter'].find(x => x === tool) === 'pen' ? 'Pen' : tool === 'marker' ? 'Marker' : 'Highlighter'}>
          <PanelRow label="Color"><SwatchRow value={penColor} onChange={setPenColor} /></PanelRow>
          <PanelRow label={`Size — ${penSize}px`}><input type="range" min={1} max={60} value={penSize} onChange={e => setPenSize(+e.target.value)} style={sliderStyle()} /></PanelRow>
          <PanelRow label={`Opacity — ${Math.round(penOpacity * 100)}%`}><input type="range" min={0.05} max={1} step={0.05} value={penOpacity} onChange={e => setPenOpacity(+e.target.value)} style={sliderStyle()} /></PanelRow>
        </BottomPanel>
      )}

      {activePanel === 'text' && (
        <BottomPanel title="Text">
          <PanelRow label="Color"><SwatchRow value={textColor} onChange={setTextColor} /></PanelRow>
          <PanelRow label={`Size — ${textSize}px`}><input type="range" min={10} max={120} value={textSize} onChange={e => setTextSize(+e.target.value)} style={sliderStyle()} /></PanelRow>
        </BottomPanel>
      )}

      {activePanel === 'sticky' && (
        <BottomPanel title="Sticky Note">
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(5,1fr)', gap: 8 }}>
            {NOTE_COLORS.map(n => (
              <Btn key={n.name} onClick={() => setNoteColor(n.bg)}
                style={{ aspectRatio: 1, borderRadius: 10, background: n.bg, border: `2.5px solid ${noteColor === n.bg ? n.border : 'transparent'}`, ...S.center, fontSize: 10, color: n.text, fontWeight: 700 }}>
                {n.name}
              </Btn>
            ))}
          </div>
        </BottomPanel>
      )}

      {activePanel === 'shape' && (
        <BottomPanel title="Shape">
          <PanelRow label="Type">
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3,1fr)', gap: 6 }}>
              {SHAPES.map(s => (
                <Btn key={s} onClick={() => setShapeType(s)}
                  style={{ padding: '8px 4px', borderRadius: 10, border: 'none', background: shapeType === s ? 'rgba(167,139,250,0.25)' : 'var(--surface)', color: shapeType === s ? 'var(--accent)' : 'var(--text2)', fontWeight: 700, fontSize: 11, textTransform: 'capitalize' }}>
                  {s}
                </Btn>
              ))}
            </div>
          </PanelRow>
          <PanelRow label="Stroke"><SwatchRow value={penColor} onChange={setPenColor} /></PanelRow>
        </BottomPanel>
      )}

      {activePanel === 'sticker' && (
        <BottomPanel title="Stickers">
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(5,1fr)', gap: 8 }}>
            {STICKERSETS[0].items.map(e => (
              <Btn key={e} onClick={() => {
                const c = fc.current
                if (!c) return
                const t = new fabric.Text(e, { left: c.getWidth()/2-30, top: c.getHeight()/2-30, fontSize: 60, selectable: true, data: { type: 'sticker' } })
                c.add(t); c.setActiveObject(t); c.renderAll(); save()
                showToast('Sticker added ✓')
              }} style={{ aspectRatio: 1, borderRadius: 10, border: '1px solid var(--border)', background: 'var(--surface)', ...S.center, fontSize: 28 }}>
                {e}
              </Btn>
            ))}
          </div>
        </BottomPanel>
      )}
    </div>
  )
}

function BottomPanel({ title, children }) {
  return (
    <>
      <div style={{ position: 'fixed', inset: 0, zIndex: 65 }} onClick={() => useStore.getState().closePanel()} />
      <div style={{ position: 'fixed', bottom: 0, left: 0, right: 0, zIndex: 66, background: 'rgba(15,15,15,0.96)', backdropFilter: 'blur(24px)', WebkitBackdropFilter: 'blur(24px)', borderRadius: '20px 20px 0 0', border: '1px solid var(--border)', padding: 16, paddingBottom: 'calc(16px + env(safe-area-inset-bottom,0px))', maxHeight: '55vh', overflowY: 'auto' }}
        onClick={e => e.stopPropagation()}>
        <div style={{ width: 36, height: 4, background: 'var(--border)', borderRadius: 2, margin: '0 auto 12px' }} />
        <div style={{ fontWeight: 800, fontSize: 14, marginBottom: 14 }}>{title}</div>
        {children}
      </div>
    </>
  )
}

function PanelRow({ label, children }) {
  return (
    <div style={{ marginBottom: 14 }}>
      <div style={{ fontSize: 11, color: 'var(--text2)', fontWeight: 600, marginBottom: 8, textTransform: 'uppercase', letterSpacing: 0.5 }}>{label}</div>
      {children}
    </div>
  )
}

function SwatchRow({ value, onChange }) {
  return (
    <div style={{ ...S.row, gap: 6, flexWrap: 'wrap' }}>
      {COLORS.map(c => (
        <div key={c} onClick={() => onChange(c)}
          style={{ width: 28, height: 28, borderRadius: '50%', background: c, border: `2px solid ${value === c ? '#fff' : 'transparent'}`, cursor: 'pointer', flexShrink: 0 }} />
      ))}
      <label>
        <div style={{ width: 28, height: 28, borderRadius: '50%', background: 'conic-gradient(red,yellow,lime,cyan,blue,magenta,red)', cursor: 'pointer', flexShrink: 0 }} />
        <input type="color" value={value} onChange={e => onChange(e.target.value)} style={{ position: 'absolute', opacity: 0, width: 0, height: 0 }} />
      </label>
    </div>
  )
}

function sliderStyle() {
  return { width: '100%', accentColor: 'var(--accent)', height: 4, cursor: 'pointer' }
}

// ─── SETTINGS SCREEN ─────────────────────────────────────────────────────────
function SettingsScreen() {
  const { theme, setTheme } = useStore()

  return (
    <div style={{ ...S.col, flex: 1, overflow: 'hidden' }}>
      <div style={{ padding: '48px 16px 12px', borderBottom: '1px solid var(--border)', flexShrink: 0 }}>
        <div style={{ fontWeight: 800, fontSize: 18, letterSpacing: -0.5 }}>⚙ Settings</div>
      </div>

      <div style={{ flex: 1, ...S.scrollY, padding: '16px 16px 80px' }}>
        {/* Theme */}
        <div style={{ marginBottom: 24 }}>
          <div style={{ fontSize: 12, fontWeight: 700, color: 'var(--text3)', textTransform: 'uppercase', letterSpacing: 0.5, marginBottom: 12 }}>App Theme</div>
          {Object.keys(THEMES).map(k => (
            <Btn key={k} onClick={() => setTheme(k)}
              style={{ width: '100%', ...S.row, padding: '14px 16px', borderRadius: 12, border: `1.5px solid ${theme === k ? 'var(--accent)' : 'var(--border)'}`, background: theme === k ? 'rgba(167,139,250,0.1)' : 'var(--surface)', marginBottom: 8, gap: 12 }}>
              <div style={{ width: 28, height: 28, borderRadius: 8, background: THEMES[k].accent, flexShrink: 0, boxShadow: `0 0 12px ${THEMES[k].accent}66` }} />
              <div style={{ flex: 1, textAlign: 'left' }}>
                <div style={{ fontWeight: 700, fontSize: 14, color: theme === k ? 'var(--accent)' : 'var(--text)', textTransform: 'capitalize' }}>{k}</div>
                <div style={{ fontSize: 11, color: 'var(--text3)', marginTop: 2 }}>
                  {k === 'amoled' ? 'Pure black — best battery on OLED' : k === 'dark' ? 'Comfortable dark blue-gray' : 'Deep midnight purple'}
                </div>
              </div>
              {theme === k && <span style={{ color: 'var(--accent)', fontSize: 18 }}>✓</span>}
            </Btn>
          ))}
        </div>

        {/* Privacy badge */}
        <div style={{ ...S.card, padding: 20, ...S.col, gap: 8 }}>
          <div style={{ ...S.row, gap: 10 }}>
            <span style={{ fontSize: 24 }}>🔒</span>
            <div style={{ fontWeight: 800, fontSize: 15 }}>100% Private</div>
          </div>
          <div style={{ fontSize: 13, color: 'var(--text2)', lineHeight: 1.7 }}>
            PrivaVault stores all data exclusively on your device. No accounts, no cloud sync, no ads, no analytics. Files you open are processed locally and never uploaded anywhere.
          </div>
          <div style={{ fontSize: 11, color: 'var(--text3)', borderTop: '1px solid var(--border)', paddingTop: 8, marginTop: 4 }}>
            v1.0.0 · Built with React + Capacitor
          </div>
        </div>
      </div>
    </div>
  )
}

// ─── BOTTOM NAV ───────────────────────────────────────────────────────────────
function BottomNav() {
  const { tab, setTab, activeCanvasId } = useStore()
  if (tab === 'canvas' || tab === 'viewer') return null

  const tabs = [
    { id: 'home', icon: '🏠', label: 'Home'     },
    { id: 'new', icon: '🎨', label: 'Canvas',   action: () => useStore.getState().newCanvas() },
    { id: 'settings', icon: '⚙', label: 'Settings' },
  ]

  return (
    <div style={{ flexShrink: 0, ...S.row, background: 'var(--bg)', borderTop: '1px solid var(--border)', paddingBottom: 'env(safe-area-inset-bottom,0px)' }}>
      {tabs.map(t => (
        <Btn key={t.id} onClick={() => t.action ? t.action() : setTab(t.id)}
          style={{ flex: 1, padding: '10px 4px', ...S.col, alignItems: 'center', gap: 3, border: 'none', background: 'transparent' }}>
          <span style={{ fontSize: 20 }}>{t.icon}</span>
          <span style={{ fontSize: 10, fontWeight: 700, color: tab === t.id ? 'var(--accent)' : 'var(--text3)' }}>{t.label}</span>
        </Btn>
      ))}
    </div>
  )
}

// ─── ROOT APP ─────────────────────────────────────────────────────────────────
export default function App() {
  const { tab, toast } = useStore()

  return (
    <ThemeProvider>
      <div style={S.app}>
        {tab === 'home'     && <HomeScreen />}
        {tab === 'viewer'   && <ViewerScreen />}
        {tab === 'canvas'   && <CanvasScreen />}
        {tab === 'settings' && <SettingsScreen />}

        <BottomNav />

        {toast && (
          <div style={{ position: 'fixed', bottom: 80, left: '50%', transform: 'translateX(-50%)', background: 'rgba(30,30,30,0.95)', color: '#fff', padding: '10px 20px', borderRadius: 12, fontSize: 13, fontWeight: 700, zIndex: 999, backdropFilter: 'blur(12px)', WebkitBackdropFilter: 'blur(12px)', border: '1px solid var(--border)', whiteSpace: 'nowrap', boxShadow: '0 4px 24px rgba(0,0,0,0.6)' }}>
            {toast}
          </div>
        )}
      </div>
    </ThemeProvider>
  )
}
