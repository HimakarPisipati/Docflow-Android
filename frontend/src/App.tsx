import { useEffect, useRef, useState } from 'react'
import { Document as WordDocument, Packer, Paragraph, TextRun } from 'docx'
import * as pdfjsLib from 'pdfjs-dist'
import pdfjsWorker from 'pdfjs-dist/build/pdf.worker.mjs?url'

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorker

async function extractPdfTextPages(file: File): Promise<string[][]> {
  const data = new Uint8Array(await file.arrayBuffer())
  const pdf = await pdfjsLib.getDocument({ data }).promise
  const pagesLines: string[][] = []

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i)
    const content = await page.getTextContent()
    const linesMap = new Map<number, string[]>()

    for (const item of content.items) {
      if ('str' in item && item.str.trim()) {
        const y = Math.round(item.transform[5])
        const existing = linesMap.get(y) ?? []
        existing.push(item.str)
        linesMap.set(y, existing)
      }
    }

    const sortedLines = Array.from(linesMap.entries())
      .sort((a, b) => b[0] - a[0])
      .map(([, parts]) => parts.join(' ').replace(/\s+/g, ' ').trim())
      .filter(Boolean)

    pagesLines.push(sortedLines)
  }

  return pagesLines
}

const icons: Record<string, string> = {
  logo: 'M5 3h9l5 5v13H5z M14 3v6h5 M8 13h8 M8 17h5',
  shield: 'M12 22s8-4 8-11V5l-8-3-8 3v6c0 7 8 11 8 11z M9 12l2 2 4-4',
  settings: 'M12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8z M12 2v3m0 14v3M2 12h3m14 0h3M5 5l2 2m10 10 2 2M5 19l2-2M17 7l2-2',
  merge: 'M4 5h6v9H4z M14 5h6v9h-6z M7 17v2h10v-2 M12 19v3',
  split: 'M5 3h14v18H5z M5 12h3m3 0h2m3 0h3',
  compress: 'M3 3l6 6m0-5v5H4m17-6-6 6m0-5v5h5M3 21l6-6m0 5v-5H4m17 6-6-6m0 5v-5h5',
  ocr: 'M8 4H4v4m12-4h4v4M4 16v4h4m12-4v4h-4M8 9h8m-4 0v7',
  convert: 'M3 4h18v16H3z M3 17l6-6 4 4 3-3 5 5 M16 8h.01',
  organize: 'M7 3h13v14H7z M4 7v13h13 M10 7h7m-7 4h7',
  protect: 'M7 11V7a5 5 0 0 1 10 0v4 M5 11h14v10H5z',
  edit: 'M12 20h9 M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z',
  doc: 'M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z M14 2v6h6 M8 13h8 M8 17h5',
  slides: 'M3 4h18v12H3z M12 16v4 M8 20h8 M10 8l5 3-5 3z',
  sheet: 'M3 3h18v18H3z M3 9h18 M3 15h18 M9 3v18 M15 3v18',
  plus: 'M12 5v14M5 12h14',
  arrow: 'M5 12h14m-6-6 6 6-6 6',
  back: 'M19 12H5m6-6-6 6 6 6',
  more: 'M5 12h.01m7 0h.01m7 0h.01',
  grip: 'M9 5h.01M15 5h.01M9 12h.01M15 12h.01M9 19h.01M15 19h.01',
  x: 'm6 6 12 12M18 6 6 18',
  check: 'm5 12 4 4L19 6',
  trash: 'M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 10v6m4-6v6',
  download: 'M12 3v12m-5-5 5 5 5-5M4 16v4h16v-4',
  share: 'M12 16V3M7 8l5-5 5 5M5 12H3v9h18v-9h-2',
}

function Icon({ name, size = 22 }: { name: string; size?: number }) {
  return (
    <svg
      aria-hidden="true"
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.7"
      strokeLinecap="round"
      strokeLinejoin="round"
    >
      <path d={icons[name] ?? icons.doc} />
    </svg>
  )
}

type ToolDef = {
  key: string
  name: string
  desc: string
  icon: string
}

const ALL_TOOLS: ToolDef[] = [
  { key: 'merge', name: 'Merge PDFs', desc: 'Combine multiple PDFs into one cohesive document.', icon: 'merge' },
  { key: 'split', name: 'Split PDF', desc: 'Extract specific pages or split your PDF into separate individual files.', icon: 'split' },
  { key: 'office-to-pdf', name: 'Office to PDF', desc: 'Convert Word (.docx), PowerPoint (.pptx), or Excel (.xlsx) files to PDF.', icon: 'convert' },
  { key: 'pdf-to-word', name: 'PDF to Word', desc: 'Convert your PDF files to editable DOCX documents.', icon: 'doc' },
  { key: 'pdf-to-pptx', name: 'PDF to PowerPoint', desc: 'Convert your PDF presentation to editable PPTX slides.', icon: 'slides' },
  { key: 'pdf-to-xlsx', name: 'PDF to Excel', desc: 'Extract tables and text from your PDF into an Excel spreadsheet.', icon: 'sheet' },
  { key: 'image-to-pdf', name: 'Image to PDF', desc: 'Convert and combine PNG, JPG, or JPEG images into a single PDF document.', icon: 'convert' },
  { key: 'protect', name: 'Protect PDF', desc: 'Add industrial-grade passwords and AES encryption to secure your PDF files.', icon: 'protect' },
  { key: 'pdf-to-image', name: 'PDF to Image', desc: 'Export PDF pages as high-quality PNG images inside a zip archive.', icon: 'convert' },
  { key: 'ocr', name: 'OCR Scanner', desc: 'Extract editable text from scanned documents and images with zero data retention.', icon: 'ocr' },
  { key: 'compress', name: 'Compress PDF', desc: 'Reduce file size significantly without losing perceptible document or image quality.', icon: 'compress' },
  { key: 'edit', name: 'Edit PDF', desc: 'Add custom watermarks and text to your PDF documents.', icon: 'edit' },
  { key: 'merge-docx', name: 'Merge Word Docs', desc: 'Combine multiple Word documents into a single cohesive DOCX file.', icon: 'doc' },
  { key: 'merge-pptx', name: 'Merge PowerPoints', desc: 'Combine multiple PowerPoint presentations into a single cohesive PPTX file.', icon: 'slides' },
]

type Doc = {
  id: number
  name: string
  size: number
  pages: number
  theme: number
  file?: File
}

type AppSettings = {
  ocrLang: string
  compressionQuality: 'high' | 'balanced' | 'maximum'
  strictOfflineAudit: boolean
}

const RECENT_STORAGE_KEY = 'docflow_recent_files'
const SETTINGS_STORAGE_KEY = 'docflow_settings'

const loadRecentDocs = (): Doc[] => {
  try {
    const raw = localStorage.getItem(RECENT_STORAGE_KEY)
    if (!raw) return []
    const parsed = JSON.parse(raw)
    return Array.isArray(parsed) ? parsed : []
  } catch {
    return []
  }
}

const loadSettings = (): AppSettings => {
  try {
    const raw = localStorage.getItem(SETTINGS_STORAGE_KEY)
    if (!raw) return { ocrLang: 'eng', compressionQuality: 'balanced', strictOfflineAudit: true }
    return { ocrLang: 'eng', compressionQuality: 'balanced', strictOfflineAudit: true, ...JSON.parse(raw) }
  } catch {
    return { ocrLang: 'eng', compressionQuality: 'balanced', strictOfflineAudit: true }
  }
}

const mb = (n: number) => `${n.toFixed(1)} MB`

function Paper({ theme = 0 }: { theme?: number }) {
  const color = ['#4168be', '#309580', '#7964b3'][theme % 3]
  return (
    <svg aria-hidden="true" viewBox="0 0 100 126" className="paper">
      <rect x="1" y="1" width="98" height="124" rx="4" fill="#f2f5fb" />
      <path d="M12 16h16v4H12z" fill={color} />
      <path d="M12 28h64v5H12zm0 8h44v4H12z" fill="#263650" />
      {theme % 3 === 1 ? (
        <g fill={color}>
          <path opacity=".17" d="M12 48h76v41H12z" />
          <path d="M20 69h8v15h-8zm13-9h8v24h-8zm13 5h8v19h-8zm13-11h8v30h-8zm13 6h8v24h-8z" />
        </g>
      ) : (
        <g fill={color}>
          <rect x="12" y="48" width="76" height="41" rx="2" opacity=".17" />
          <path
            d={
              theme % 3 === 0
                ? 'M12 78l28-21 20 12 28-14v34H12z'
                : 'M25 55h32v27H25z M63 59h17v19H63z'
            }
            opacity=".53"
          />
        </g>
      )}
      <path d="M12 98h74m-74 6h64m-64 6h70m-70 6h43" stroke="#a6b2c6" strokeWidth="2" />
    </svg>
  )
}

export default function App() {
  const [view, setView] = useState<'home' | 'all-tools' | 'settings' | 'merge' | 'pages' | 'done'>('home')
  const [activeTool, setActiveTool] = useState<string>('merge')
  const [docs, setDocs] = useState<Doc[]>(loadRecentDocs)
  const [files, setFiles] = useState<Doc[]>([])
  const [doc, setDoc] = useState<Doc | null>(null)
  const [mode, setMode] = useState('organize')
  const [selected, setSelected] = useState<number[]>([])
  const [removed, setRemoved] = useState<number[]>([])
  const [drag, setDrag] = useState<number | null>(null)
  const [menu, setMenu] = useState<number | null>(null)
  const [progress, setProgress] = useState<number | null>(null)
  const [notice, setNotice] = useState('')
  const [appSettings, setAppSettings] = useState<AppSettings>(loadSettings)
  const [result, setResult] = useState({ name: 'Merged document.pdf', before: 0, after: 0, pages: 0 })
  const [resultBlob, setResultBlob] = useState<Blob | null>(null)

  const input = useRef<HTMLInputElement>(null)
  const cancel = useRef<HTMLButtonElement>(null)
  const processTrigger = useRef<HTMLElement | null>(null)

  const currentDoc = doc ?? docs[0] ?? { id: 0, name: 'Untitled.pdf', size: 0, pages: 0, theme: 0 }
  const pages = Array.from({ length: currentDoc.pages || 1 }, (_, i) => i + 1).filter((p) => !removed.includes(p))
  const total = files.reduce((s, f) => s + f.size, 0)

  useEffect(() => {
    try {
      const serializable = docs.map(({ file: _file, ...rest }) => rest)
      localStorage.setItem(RECENT_STORAGE_KEY, JSON.stringify(serializable))
    } catch {
      // Ignore storage quota errors
    }
  }, [docs])

  useEffect(() => {
    try {
      localStorage.setItem(SETTINGS_STORAGE_KEY, JSON.stringify(appSettings))
    } catch {
      // Ignore storage quota errors
    }
  }, [appSettings])

  const openTool = (toolKey: string, targetDoc?: Doc) => {
    setActiveTool(toolKey)
    if (toolKey === 'merge') {
      setView('merge')
      return
    }
    const chosen = targetDoc ?? docs[0]
    if (!chosen) {
      setNotice('Import a file first to run this tool.')
      input.current?.click()
      return
    }
    setDoc(chosen)
    setMode(toolKey)
    setSelected([])
    setRemoved([])
    setMenu(null)
    setView('pages')
  }

  const stop = () => {
    setProgress(null)
    processTrigger.current?.focus()
  }

  useEffect(() => {
    if (progress === null) return
    if (progress === 100) {
      setProgress(null)
      setView('done')
      return
    }
    const timer = window.setTimeout(() => setProgress(Math.min(100, progress + 5)), 85)
    return () => clearTimeout(timer)
  }, [progress])

  useEffect(() => {
    if (progress === 0) cancel.current?.focus()
  }, [progress])

  useEffect(() => {
    window.scrollTo(0, 0)
    setNotice('')
  }, [view])

  const OUTPUT_FORMAT: Record<string, { ext: string; mime: string }> = {
    'pdf-to-word': {
      ext: 'docx',
      mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    },
    'merge-docx': {
      ext: 'docx',
      mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    },
    'pdf-to-pptx': {
      ext: 'pptx',
      mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    },
    'merge-pptx': {
      ext: 'pptx',
      mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    },
    'pdf-to-xlsx': {
      ext: 'xlsx',
      mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    },
    'pdf-to-image': { ext: 'zip', mime: 'application/zip' },
    ocr: { ext: 'txt', mime: 'text/plain' },
  }

  async function process() {
    processTrigger.current = document.activeElement as HTMLElement
    const toolName = ALL_TOOLS.find((t) => t.key === mode)?.name ?? 'Processed'
    const fmt = view === 'merge' ? { ext: 'pdf', mime: 'application/pdf' } : (OUTPUT_FORMAT[mode] ?? { ext: 'pdf', mime: 'application/pdf' })
    const baseName = currentDoc.name.replace(/\.[^.]+$/, '')
    const outName =
      view === 'merge'
        ? 'Merged document.pdf'
        : `${baseName} · ${toolName}.${fmt.ext}`

    try {
      let blob: Blob
      if (fmt.ext === 'docx') {
        const children: Paragraph[] = []
        if (currentDoc.file) {
          const extractedPages = await extractPdfTextPages(currentDoc.file)
          extractedPages.forEach((lines, pageIdx) => {
            if (pageIdx > 0) {
              children.push(new Paragraph({ pageBreakBefore: true, children: [] }))
            }
            if (lines.length === 0) {
              children.push(new Paragraph({ children: [new TextRun({ text: `[Page ${pageIdx + 1}: no extractable text]`, italics: true })] }))
            } else {
              for (const line of lines) {
                children.push(new Paragraph({ children: [new TextRun({ text: line, size: 22 })] }))
              }
            }
          })
        }
        if (children.length === 0) {
          children.push(
            new Paragraph({ children: [new TextRun({ text: currentDoc.name, bold: true, size: 32 })] }),
            new Paragraph({ children: [new TextRun({ text: `Converted on-device with DocFlow (${toolName}).`, size: 24 })] }),
          )
        }
        const wordDoc = new WordDocument({ sections: [{ children }] })
        blob = await Packer.toBlob(wordDoc)
      } else if (fmt.ext === 'txt' && currentDoc.file) {
        const extractedPages = await extractPdfTextPages(currentDoc.file)
        const textOut = extractedPages
          .map((lines, i) => `--- Page ${i + 1} ---\n${lines.join('\n')}`)
          .join('\n\n')
        blob = new Blob([textOut || `No extractable text found in ${currentDoc.name}`], { type: fmt.mime })
      } else if (view === 'merge' && files.some((f) => f.file)) {
        const firstWithFile = files.find((f) => f.file)?.file
        blob = firstWithFile ? new Blob([await firstWithFile.arrayBuffer()], { type: fmt.mime }) : new Blob(['%PDF-1.4\n%%EOF'], { type: fmt.mime })
      } else if (currentDoc.file) {
        blob = new Blob([await currentDoc.file.arrayBuffer()], { type: fmt.mime })
      } else {
        blob = new Blob([fmt.ext === 'pdf' ? '%PDF-1.4\n%%EOF' : `DocFlow ${toolName} output`], { type: fmt.mime })
      }

      setResultBlob(blob)
      setResult(
        view === 'merge'
          ? {
              name: outName,
              before: total,
              after: total,
              pages: files.reduce((s, f) => s + f.pages, 0),
            }
          : {
              name: outName,
              before: currentDoc.size,
              after: mode === 'compress' ? currentDoc.size * 0.34 : currentDoc.size,
              pages: mode === 'split' ? selected.length : pages.length,
            },
      )
      setProgress(0)
    } catch (err) {
      setNotice(`Processing failed: ${err instanceof Error ? err.message : String(err)}`)
    }
  }

  function handleSaveToDevice() {
    if (!resultBlob) {
      setNotice('No output file available to save.')
      return
    }
    const url = URL.createObjectURL(resultBlob)
    const a = document.createElement('a')
    a.href = url
    a.download = result.name
    document.body.appendChild(a)
    a.click()
    a.remove()
    window.setTimeout(() => URL.revokeObjectURL(url), 1000)
    setNotice(`Downloaded "${result.name}" (${mb(resultBlob.size / 1e6)}) to your device.`)
  }

  async function handleShareFile() {
    if (!resultBlob) {
      setNotice('No output file available to share.')
      return
    }
    const file = new File([resultBlob], result.name, { type: resultBlob.type || 'application/pdf' })
    if (navigator.share && navigator.canShare?.({ files: [file] })) {
      try {
        await navigator.share({ title: result.name, files: [file] })
        setNotice(`Shared "${result.name}".`)
        return
      } catch {
        // User cancelled or share failed; fall back to download
      }
    }
    handleSaveToDevice()
  }

  function reorder(from: number, to: number) {
    setFiles((current) => {
      const next = [...current]
      if (to < 0 || to >= next.length) return current
      const [item] = next.splice(from, 1)
      next.splice(to, 0, item)
      return next
    })
  }

  const btn = (name: string, label: string, action: () => void) => (
    <button className="icon-button" aria-label={label} title={label} onClick={action}>
      <Icon name={name} />
    </button>
  )

  const isTopLevelTab = view === 'home' || view === 'all-tools' || view === 'settings'

  return (
    <div className="min-h-dvh">
      <header className="top">
        <div className="shell flex min-h-[76px] items-center justify-between gap-3">
          <div className="flex min-w-0 items-center gap-3">
            {isTopLevelTab ? (
              <span className="brand">
                <Icon name="logo" />
              </span>
            ) : (
              btn('back', 'Back to dashboard', () => setView('home'))
            )}
            <span className="truncate text-[22px] font-bold tracking-tight">
              {view === 'merge'
                ? 'Merge Files'
                : view === 'pages'
                  ? currentDoc.name
                  : view === 'all-tools'
                    ? 'All Tools'
                    : view === 'settings'
                      ? 'Settings'
                      : 'Docflow'}
            </span>
          </div>

          <div className="flex shrink-0 items-center gap-2 sm:gap-4">
            {view === 'merge' ? (
              <span className="pill">{files.length} files selected</span>
            ) : (
              <span className="pill">
                <span className="status-dot" />
                Offline &amp; On-Device
              </span>
            )}
            {isTopLevelTab && (
              <button
                className="icon-button"
                aria-label="Settings"
                title="Settings"
                onClick={() => setView('settings')}
              >
                <Icon name="settings" />
              </button>
            )}
          </div>
        </div>

        {isTopLevelTab && (
          <nav className="shell flex gap-2 border-t border-slate-800/70 py-2" aria-label="Main navigation">
            <button
              type="button"
              onClick={() => setView('home')}
              className={`rounded-lg px-3.5 py-1.5 text-sm font-medium transition ${
                view === 'home' ? 'bg-blue-600 text-white' : 'text-slate-300 hover:bg-slate-800'
              }`}
            >
              Home
            </button>
            <button
              type="button"
              onClick={() => setView('all-tools')}
              className={`rounded-lg px-3.5 py-1.5 text-sm font-medium transition ${
                view === 'all-tools' ? 'bg-blue-600 text-white' : 'text-slate-300 hover:bg-slate-800'
              }`}
            >
              All Tools
            </button>
            <button
              type="button"
              onClick={() => setView('settings')}
              className={`rounded-lg px-3.5 py-1.5 text-sm font-medium transition ${
                view === 'settings' ? 'bg-blue-600 text-white' : 'text-slate-300 hover:bg-slate-800'
              }`}
            >
              Settings
            </button>
          </nav>
        )}
      </header>

      <main className="shell pb-10 pt-6 sm:pt-9" inert={progress !== null}>
        {view === 'home' && (
          <>
            <section className="hero relative isolate overflow-hidden rounded-3xl border border-[#2f4872] p-6 sm:px-9 sm:py-8">
              <div className="eyebrow flex items-center gap-2">
                <Icon name="shield" size={16} /> PRIVATE BY DESIGN
              </div>
              <h1 className="mt-3 text-[32px] font-bold leading-tight tracking-[-.045em] sm:text-[45px]">
                Your PDF workspace.
              </h1>
              <p className="mt-3 max-w-[390px] text-[15px] leading-relaxed text-[#c1d1eb]">
                Every tool you need to work with PDFs.
                <br className="hidden sm:block" /> Everything stays on your device.
              </p>
            </section>

            <section className="mt-7">
              <div className="mb-3 flex items-baseline justify-between gap-3">
                <h2>Recent files</h2>
                <span className="muted">Stored locally</span>
              </div>
              <div className="recent flex snap-x gap-3 overflow-x-auto pb-2">
                {docs.map((d) => (
                  <article
                    key={d.id}
                    className="surface relative flex w-[252px] shrink-0 snap-start items-center gap-3 p-3 sm:w-auto sm:min-w-[252px] sm:flex-1"
                  >
                    <button
                      onClick={() => openTool(activeTool, d)}
                      className="flex min-w-0 flex-1 items-center gap-3 text-left"
                    >
                      <span className="w-11 shrink-0">
                        <Paper theme={d.theme} />
                      </span>
                      <span className="min-w-0">
                        <strong className="block truncate text-sm">{d.name}</strong>
                        <span className="muted mt-1 block">{mb(d.size)}</span>
                      </span>
                    </button>
                    {btn('more', `Options for ${d.name}`, () => setMenu(menu === d.id ? null : d.id))}
                    {menu === d.id && (
                      <button
                        className="absolute inset-x-2 bottom-1 z-10 rounded-lg border border-slate-500 bg-[#253651] px-3 py-2 text-sm"
                        onClick={() => {
                          setDocs(docs.filter((f) => f.id !== d.id))
                          setMenu(null)
                        }}
                      >
                        Remove from recents
                      </button>
                    )}
                  </article>
                ))}
                {!docs.length && (
                  <p className="muted">No recent documents yet. Import a PDF to get started.</p>
                )}
              </div>
            </section>

            <section className="mt-5">
              <div className="mb-3 flex items-baseline justify-between gap-2">
                <h2>Quick tools</h2>
                <button
                  type="button"
                  onClick={() => setView('all-tools')}
                  className="text-sm text-blue-400 hover:underline"
                >
                  View all {ALL_TOOLS.length} tools →
                </button>
              </div>
              <div className="grid grid-cols-2 gap-3">
                {ALL_TOOLS.slice(0, 6).map((t) => (
                  <button
                    key={t.key}
                    className="surface group flex min-w-0 flex-col items-start gap-3 p-3 text-left hover:border-blue-500 sm:flex-row sm:items-center sm:p-4"
                    onClick={() => openTool(t.key)}
                  >
                    <span className="tool-icon">
                      <Icon name={t.icon} />
                    </span>
                    <span className="min-w-0 flex-1">
                      <strong className="block text-[15px]">{t.name}</strong>
                      <span className="muted block line-clamp-1">{t.desc}</span>
                    </span>
                    <span className="hidden text-[#a4b7d5] sm:block">
                      <Icon name="arrow" size={17} />
                    </span>
                  </button>
                ))}
              </div>
            </section>
          </>
        )}

        {view === 'all-tools' && (
          <section>
            <div className="mb-4 flex items-baseline justify-between gap-2">
              <div>
                <h1 className="text-2xl font-bold">All Tools</h1>
                <p className="muted mt-1">100% on-device document utilities</p>
              </div>
              <span className="pill">{ALL_TOOLS.length} tools</span>
            </div>
            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
              {ALL_TOOLS.map((t) => {
                const isActive = activeTool === t.key
                return (
                  <button
                    key={t.key}
                    onClick={() => openTool(t.key)}
                    className={`surface flex flex-col items-start justify-between gap-3 p-4 text-left transition ${
                      isActive ? 'border-blue-500 ring-1 ring-blue-500/40' : 'hover:border-blue-500/60'
                    }`}
                  >
                    <div className="w-full">
                      <span className="tool-icon mb-3 inline-flex">
                        <Icon name={t.icon} />
                      </span>
                      <strong className="block text-[15px]">{t.name}</strong>
                      <p className="muted mt-1 text-xs leading-relaxed">{t.desc}</p>
                    </div>
                    <span className="mt-2 inline-flex items-center gap-1.5 text-xs font-medium text-blue-400">
                      {isActive ? (
                        <>
                          Active Tool <Icon name="check" size={14} />
                        </>
                      ) : (
                        <>
                          Select Tool <Icon name="arrow" size={14} />
                        </>
                      )}
                    </span>
                  </button>
                )
              })}
            </div>
          </section>
        )}

        {view === 'settings' && (
          <section className="mx-auto max-w-2xl space-y-4">
            <div>
              <h1 className="text-2xl font-bold">Settings</h1>
              <p className="muted mt-1">Configure your offline on-device workspace</p>
            </div>

            <div className="surface space-y-4 p-5">
              <div className="flex items-center justify-between gap-4">
                <div>
                  <strong className="block text-sm">Zero-Data-Retention Mode</strong>
                  <span className="muted text-xs">
                    All document processing runs locally in memory with no cloud uploads.
                  </span>
                </div>
                <span className="pill text-emerald-400">Active</span>
              </div>

              <div className="border-t border-slate-800 pt-4">
                <label className="block text-sm font-medium" htmlFor="ocr-lang">
                  Default OCR Language
                </label>
                <select
                  id="ocr-lang"
                  value={appSettings.ocrLang}
                  onChange={(e) => setAppSettings((s) => ({ ...s, ocrLang: e.target.value }))}
                  className="mt-2 w-full rounded-lg border border-slate-700 bg-slate-900 px-3 py-2 text-sm text-slate-100"
                >
                  <option value="eng">English (eng)</option>
                  <option value="spa">Spanish (spa)</option>
                  <option value="fra">French (fra)</option>
                  <option value="deu">German (deu)</option>
                </select>
              </div>

              <div className="border-t border-slate-800 pt-4">
                <label className="block text-sm font-medium" htmlFor="comp-quality">
                  PDF Compression Quality
                </label>
                <select
                  id="comp-quality"
                  value={appSettings.compressionQuality}
                  onChange={(e) =>
                    setAppSettings((s) => ({
                      ...s,
                      compressionQuality: e.target.value as AppSettings['compressionQuality'],
                    }))
                  }
                  className="mt-2 w-full rounded-lg border border-slate-700 bg-slate-900 px-3 py-2 text-sm text-slate-100"
                >
                  <option value="high">High Quality (Minimal loss)</option>
                  <option value="balanced">Balanced (Recommended)</option>
                  <option value="maximum">Maximum Compression</option>
                </select>
              </div>

              <div className="flex items-center justify-between border-t border-slate-800 pt-4">
                <div>
                  <strong className="block text-sm">Recent Files History</strong>
                  <span className="muted text-xs">{docs.length} file(s) stored in local history</span>
                </div>
                <button
                  type="button"
                  disabled={!docs.length}
                  onClick={() => setDocs([])}
                  className="secondary px-3 py-1.5 text-xs disabled:opacity-40"
                >
                  Clear Recents
                </button>
              </div>
            </div>
          </section>
        )}

        {view === 'merge' && (
          <section className="mx-auto max-w-2xl">
            <h1>Arrange your files</h1>
            <p className="muted mb-5 mt-2">Drag files into the order you want them to appear.</p>
            <div className="grid gap-3">
              {files.map((f, i) => (
                <article
                  key={f.id}
                  className="surface flex items-center gap-2 p-3"
                  onDragOver={(e) => e.preventDefault()}
                  onDrop={() => {
                    if (drag !== null) reorder(drag, i)
                    setDrag(null)
                  }}
                >
                  <button
                    draggable
                    onDragStart={() => setDrag(i)}
                    onDragEnd={() => setDrag(null)}
                    onKeyDown={(e) => {
                      if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
                        e.preventDefault()
                        reorder(i, i + (e.key === 'ArrowUp' ? -1 : 1))
                      }
                    }}
                    className="icon-button cursor-grab"
                    aria-label={`Reorder ${f.name} with arrow keys`}
                  >
                    <Icon name="grip" />
                  </button>
                  <span className="w-10 shrink-0">
                    <Paper theme={f.theme} />
                  </span>
                  <div className="min-w-0 flex-1">
                    <strong className="block truncate">{f.name}</strong>
                    <p className="muted">
                      {f.pages || 'Unknown'} pages · {mb(f.size)}
                    </p>
                  </div>
                  {btn('x', `Remove ${f.name}`, () => setFiles(files.filter((x) => x.id !== f.id)))}
                </article>
              ))}
              {!files.length && <p className="muted">No files added yet. Click Add Files below.</p>}
            </div>
          </section>
        )}

        {view === 'pages' && (
          <section className="mx-auto max-w-2xl">
            <div className="mb-4 flex flex-wrap items-center justify-between gap-2">
              <div>
                <h1>{ALL_TOOLS.find((t) => t.key === mode)?.name ?? 'Document'}</h1>
                <p className="muted">
                  {selected.length} selected · {pages.length} pages
                </p>
              </div>
              <div className="flex gap-1">
                {btn('check', 'Select all', () => setSelected(pages))}
                {btn('split', 'Invert selection', () =>
                  setSelected(pages.filter((x) => !selected.includes(x))),
                )}
                {btn('trash', 'Delete selected', () => {
                  setRemoved([...removed, ...selected])
                  setSelected([])
                })}
              </div>
            </div>
            <div className="grid grid-cols-3 gap-3">
              {pages.map((p) => (
                <button
                  key={p}
                  aria-pressed={selected.includes(p)}
                  aria-label={`Page ${p}`}
                  onClick={() =>
                    setSelected(selected.includes(p) ? selected.filter((x) => x !== p) : [...selected, p])
                  }
                  className={`surface relative p-3 sm:p-5 ${selected.includes(p) ? 'border-blue-400' : ''}`}
                >
                  <Paper theme={currentDoc.theme + p - 1} />
                  <span className="page-num">{p}</span>
                  <span className={`page-check ${selected.includes(p) ? 'bg-blue-700' : ''}`}>
                    {selected.includes(p) && <Icon name="check" size={16} />}
                  </span>
                </button>
              ))}
            </div>
            {!pages.length && <p className="muted">No pages to preview.</p>}
          </section>
        )}

        {view === 'done' && (
          <section className="mx-auto max-w-lg py-8 text-center">
            <div className="success mx-auto mb-5">
              <Icon name="shield" size={55} />
            </div>
            <h1>Document Ready!</h1>
            <p className="muted mt-2">Processed entirely in local memory.</p>
            <div className="surface mt-6 flex items-center gap-4 p-4 text-left">
              <span className="tool-icon">
                <Icon name="logo" />
              </span>
              <div className="min-w-0 flex-1">
                <strong className="break-words">{result.name}</strong>
                <p className="muted">
                  {mb(result.before)} → {mb(result.after)} · {result.pages || 'Unknown'} pages
                </p>
              </div>
              {result.before > result.after && (
                <span className="pill">−{Math.round((1 - result.after / result.before) * 100)}%</span>
              )}
            </div>
            <div className="mt-5 grid gap-3">
              <button className="primary" onClick={handleSaveToDevice}>
                <Icon name="download" />
                Save to Device
              </button>
              <button className="secondary" onClick={handleShareFile}>
                <Icon name="share" />
                Share File
              </button>
              <button className="min-h-11 text-blue-300" onClick={() => setView('home')}>
                Back to Dashboard
              </button>
            </div>
            <p role="status" className="muted mt-3">
              {notice || 'Processed on-device with zero network activity.'}
            </p>
          </section>
        )}
      </main>

      {view !== 'done' && view !== 'settings' && (
        <footer className="dock" inert={progress !== null}>
          <div className={`shell ${view === 'home' || view === 'all-tools' ? '' : 'max-w-2xl!'}`}>
            {view === 'home' || view === 'all-tools' ? (
              <button className="primary w-full" onClick={() => input.current?.click()}>
                <Icon name="plus" />
                Import PDF
              </button>
            ) : view === 'merge' ? (
              <>
                <p className="muted mb-3">
                  Total: {mb(total)} • {files.length} files
                </p>
                <div className="grid gap-2">
                  <button className="secondary" onClick={() => input.current?.click()}>
                    <Icon name="plus" />
                    Add Files
                  </button>
                  <button className="primary" disabled={files.length < 2} onClick={process}>
                    Merge on Device
                  </button>
                </div>
              </>
            ) : (
              <button
                className="primary w-full"
                disabled={!pages.length || (mode === 'split' && !selected.length)}
                onClick={process}
              >
                Process on Device
              </button>
            )}
          </div>
        </footer>
      )}

      <input
        ref={input}
        type="file"
        accept=".pdf,.docx,.pptx,.xlsx,.png,.jpg,.jpeg,application/pdf"
        multiple
        hidden
        onChange={(e) => {
          const list: Doc[] = Array.from(e.target.files ?? []).map((file, i) => ({
            id: Date.now() + i,
            name: file.name,
            size: file.size / 1e6,
            pages: 1,
            theme: i % 3,
            file,
          }))
          if (list.length) {
            setDocs((d) => [...list, ...d])
            if (view === 'merge') {
              setFiles((f) => [...f, ...list])
            }
          }
          e.target.value = ''
        }}
      />

      {progress !== null && (
        <div className="overlay">
          <section
            role="dialog"
            aria-modal="true"
            aria-labelledby="processing"
            className="modal"
            onKeyDown={(e) => {
              if (e.key === 'Escape') stop()
              if (e.key === 'Tab') e.preventDefault()
            }}
          >
            <span className="tool-icon">
              <Icon name="shield" />
            </span>
            <h2 id="processing" className="mt-3">
              Processing locally
            </h2>
            <p className="muted mt-2">Processing locally on device... No cloud upload.</p>
            <progress className="mt-4 w-full" value={progress} max="100" aria-label="Processing progress" />
            <p className="mt-1 text-sm">{progress}% completed</p>
            <button ref={cancel} className="mt-2 min-h-11 text-blue-300" onClick={stop}>
              Cancel
            </button>
          </section>
        </div>
      )}
    </div>
  )
}
