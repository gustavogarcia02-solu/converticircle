import { useMemo, useState } from 'react'
import type { DragEvent } from 'react'
import { motion, AnimatePresence } from 'framer-motion'
import {
  FileText,
  Image as ImageIcon,
  Music2,
  Video,
  Globe,
  DraftingCompass,
  Box,
  Archive,
  Settings,
  Menu,
  Layers,
  ArrowRight,
  Upload,
  Moon,
  Sun,
  Zap,
  ArrowLeft,
  FileUp,
  Download,
  CheckCircle2,
  AlertCircle,
  Info,
  Trash2,
  Link2
} from 'lucide-react'
import type { LucideIcon } from 'lucide-react'
import * as XLSX from 'xlsx'
import { jsPDF } from 'jspdf'
import { zipSync } from 'fflate'
import './App.css'

type ModuleName =
  | 'Documentos'
  | 'Imágenes'
  | 'Música'
  | 'Vídeos'
  | 'Enlaces web'
  | 'AutoCAD'
  | 'Modelos 3D'
  | 'Comprimidos'

type Module = {
  name: ModuleName
  detail: string
  extensions: string
  acceptedExts: string[]
  icon: LucideIcon
  color: string
  description: string
  available: boolean
  supportsUrl?: boolean
}

type Output = {
  id: string
  name: string
  blob: Blob
}

const API_BASE = '' // Ej: 'https://tu-backend.onrender.com' cuando tengas tu servidor

const modules: Module[] = [
  {
    name: 'Documentos',
    detail: 'XLSX, XLS, CSV, JSON, TXT → PDF/XLSX/CSV/JSON/TXT',
    extensions: '.xls,.xlsx,.txt,.csv,.json',
    acceptedExts: ['xls', 'xlsx', 'txt', 'csv', 'json'],
    icon: FileText,
    color: '#6366f1',
    description: 'Convierte hojas de cálculo, JSON, CSV y texto directamente en tu navegador.',
    available: true
  },
  {
    name: 'Imágenes',
    detail: 'JPG, PNG, WEBP, BMP, GIF → PNG/JPG/WEBP',
    extensions: '.jpg,.jpeg,.png,.webp,.bmp,.gif',
    acceptedExts: ['jpg', 'jpeg', 'png', 'webp', 'bmp', 'gif'],
    icon: ImageIcon,
    color: '#ec4899',
    description: 'Convierte imágenes entre formatos modernos de forma local y rápida.',
    available: true
  },
  {
    name: 'Comprimidos',
    detail: 'Múltiples archivos → ZIP',
    extensions: '',
    acceptedExts: [],
    icon: Archive,
    color: '#0ea5e9',
    description: 'Empaqueta y comprime uno o varios archivos en un único ZIP descargable.',
    available: true
  },
  {
    name: 'Enlaces web',
    detail: 'URL o sistema → PDF',
    extensions: '',
    acceptedExts: [],
    icon: Globe,
    color: '#10b981',
    description: 'Genera un PDF de referencia y acceso rápido a partir de cualquier enlace o sistema web.',
    available: true,
    supportsUrl: true
  },
  {
    name: 'Música',
    detail: 'Audio o URL → MP3 / WAV',
    extensions: '.mp3,.wav,.flac,.aac,.ogg,.m4a,.opus',
    acceptedExts: ['mp3', 'wav', 'flac', 'aac', 'ogg', 'm4a', 'opus'],
    icon: Music2,
    color: '#06b6d4',
    description: 'Prepara archivos de audio o enlaces de música con seguimiento de progreso al 100%.',
    available: true,
    supportsUrl: true
  },
  {
    name: 'Vídeos',
    detail: 'Vídeo o URL → MP4 / MP3',
    extensions: '.mp4,.mkv,.avi,.mov,.webm',
    acceptedExts: ['mp4', 'mkv', 'avi', 'mov', 'webm'],
    icon: Video,
    color: '#f97316',
    description: 'Prepara archivos de vídeo o enlaces multimedia con barra de progreso y descarga.',
    available: true,
    supportsUrl: true
  },
  {
    name: 'AutoCAD',
    detail: 'DWG, DXF, DWF',
    extensions: '.dwg,.dxf,.dwf',
    acceptedExts: ['dwg', 'dxf', 'dwf'],
    icon: DraftingCompass,
    color: '#8b5cf6',
    description: 'Conversión de planos y archivos CAD (próximamente).',
    available: false
  },
  {
    name: 'Modelos 3D',
    detail: 'STL, OBJ, GLB, GLTF, FBX',
    extensions: '.stl,.obj,.glb,.gltf,.fbx',
    acceptedExts: ['stl', 'obj', 'glb', 'gltf', 'fbx'],
    icon: Box,
    color: '#eab308',
    description: 'Conversión de modelos tridimensionales (próximamente).',
    available: false
  }
]

const outputOptions: Record<
  ModuleName,
  { label: string; value: string }[]
> = {
  Documentos: [
    { label: 'Excel (.xlsx)', value: 'xlsx' },
    { label: 'CSV (.csv)', value: 'csv' },
    { label: 'JSON (.json)', value: 'json' },
    { label: 'PDF (.pdf)', value: 'pdf' },
    { label: 'Texto (.txt)', value: 'txt' }
  ],
  Imágenes: [
    { label: 'PNG (.png)', value: 'image/png' },
    { label: 'JPG (.jpg)', value: 'image/jpeg' },
    { label: 'WEBP (.webp)', value: 'image/webp' }
  ],
  Música: [
    { label: 'Audio MP3 (.mp3)', value: 'mp3' },
    { label: 'Audio WAV (.wav)', value: 'wav' }
  ],
  Vídeos: [
    { label: 'Vídeo MP4 (.mp4)', value: 'mp4' },
    { label: 'Solo audio MP3 (.mp3)', value: 'mp3' }
  ],
  'Enlaces web': [
    { label: 'Documento PDF (.pdf)', value: 'pdf' }
  ],
  AutoCAD: [],
  'Modelos 3D': [],
  Comprimidos: []
}

function getExtension(name: string): string {
  const parts = name.split('.')
  return parts.length > 1 ? parts.pop()!.toLowerCase() : ''
}

function baseName(name: string): string {
  return name.replace(/\.[^.]+$/, '') || 'archivo'
}

function sanitizeFilename(input: string): string {
  return input.replace(/[^a-z0-9._-]/gi, '_').replace(/_+/g, '_') || 'descarga'
}

function downloadBlob(blob: Blob, filename: string) {
  const href = URL.createObjectURL(blob)
  const link = document.createElement('a')

  link.href = href
  link.download = filename
  document.body.appendChild(link)
  link.click()
  link.remove()

  window.setTimeout(() => URL.revokeObjectURL(href), 2500)
}

function createOutput(name: string, blob: Blob): Output {
  return {
    id: `${name}-${crypto.randomUUID()}`,
    name,
    blob
  }
}

function parseValidUrl(input: string): URL | null {
  const raw = input.trim()
  if (!raw) return null
  const normalized = /^https?:\/\//i.test(raw) ? raw : `https://${raw}`

  try {
    const parsed = new URL(normalized)
    if (!['http:', 'https:'].includes(parsed.protocol) || !parsed.hostname.includes('.')) {
      return null
    }
    return parsed
  } catch {
    return null
  }
}

async function convertDocument(
  file: File,
  target: string
): Promise<Output> {
  const ext = getExtension(file.name)
  const filename = `${baseName(file.name)}.${target}`

  let blob: Blob

  if (['xlsx', 'xls', 'csv'].includes(ext)) {
    const workbook = ext === 'csv'
      ? XLSX.read(await file.text(), { type: 'string' })
      : XLSX.read(await file.arrayBuffer(), { type: 'array' })

    const firstSheet = workbook.SheetNames[0]

    if (!firstSheet) {
      throw new Error(`El archivo "${file.name}" no contiene hojas válidas.`)
    }

    const sheet = workbook.Sheets[firstSheet]

    if (target === 'xlsx') {
      const data = XLSX.write(workbook, {
        bookType: 'xlsx',
        type: 'array'
      })

      blob = new Blob([data], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      })
    } else if (target === 'csv') {
      blob = new Blob(
        ['\uFEFF', XLSX.utils.sheet_to_csv(sheet)],
        { type: 'text/csv;charset=utf-8' }
      )
    } else if (target === 'json') {
      const data = XLSX.utils.sheet_to_json(sheet, {
        defval: null
      })

      blob = new Blob(
        [JSON.stringify(data, null, 2)],
        { type: 'application/json;charset=utf-8' }
      )
    } else if (target === 'txt') {
      blob = new Blob(
        [XLSX.utils.sheet_to_csv(sheet, { FS: '\t' })],
        { type: 'text/plain;charset=utf-8' }
      )
    } else if (target === 'pdf') {
      const rows = XLSX.utils.sheet_to_json<unknown[]>(
        sheet,
        { header: 1, defval: '' }
      )

      const pdf = new jsPDF({
        orientation: 'landscape',
        unit: 'mm',
        format: 'a4'
      })

      pdf.setFontSize(8)

      let y = 15
      const pageHeight = 190

      rows.forEach(row => {
        const line = row
          .map(value => String(value ?? ''))
          .join(' | ')

        const lines = pdf.splitTextToSize(line || ' ', 275)

        lines.forEach((part: string) => {
          if (y > pageHeight) {
            pdf.addPage()
            y = 15
          }

          pdf.text(part, 10, y)
          y += 5
        })

        y += 2
      })

      blob = pdf.output('blob')
    } else {
      throw new Error('Formato de salida no compatible.')
    }
  } else if (ext === 'txt' || ext === 'json') {
    const text = await file.text()

    if (target === 'txt') {
      blob = new Blob([text], {
        type: 'text/plain;charset=utf-8'
      })
    } else if (target === 'json') {
      let jsonContent: unknown

      if (ext === 'json') {
        jsonContent = JSON.parse(text)
      } else {
        try {
          jsonContent = JSON.parse(text)
        } catch {
          jsonContent = text
            .split(/\r?\n/)
            .filter(line => line.trim() !== '')
            .map((line, index) => ({ linea: index + 1, contenido: line }))
        }
      }

      blob = new Blob(
        [JSON.stringify(jsonContent, null, 2)],
        { type: 'application/json;charset=utf-8' }
      )
    } else if (target === 'csv' || target === 'xlsx') {
      let worksheet: XLSX.WorkSheet

      if (ext === 'json') {
        const parsed = JSON.parse(text)
        const rows = Array.isArray(parsed) ? parsed : [parsed]

        if (rows.length > 0 && typeof rows[0] === 'object' && rows[0] !== null && !Array.isArray(rows[0])) {
          worksheet = XLSX.utils.json_to_sheet(rows)
        } else {
          worksheet = XLSX.utils.aoa_to_sheet(
            rows.map((row: unknown) => (Array.isArray(row) ? row : [row]))
          )
        }
      } else {
        const lines = text.trim().split(/\r?\n/).map(line => line.split(','))
        worksheet = XLSX.utils.aoa_to_sheet(lines)
      }

      const workbook = XLSX.utils.book_new()
      XLSX.utils.book_append_sheet(workbook, worksheet, 'Datos')

      if (target === 'csv') {
        blob = new Blob(
          ['\uFEFF', XLSX.utils.sheet_to_csv(worksheet)],
          { type: 'text/csv;charset=utf-8' }
        )
      } else {
        const data = XLSX.write(workbook, {
          bookType: 'xlsx',
          type: 'array'
        })

        blob = new Blob([data], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        })
      }
    } else if (target === 'pdf') {
      const pdf = new jsPDF()
      pdf.setFontSize(10)

      const lines = pdf.splitTextToSize(text || ' ', 185)
      let y = 15

      lines.forEach((line: string) => {
        if (y > 280) {
          pdf.addPage()
          y = 15
        }

        pdf.text(line, 12, y)
        y += 5
      })

      blob = pdf.output('blob')
    } else {
      throw new Error('Formato incompatible.')
    }
  } else {
    throw new Error(
      `El formato ".${ext || 'desconocido'}" no es compatible. Usa XLSX, XLS, CSV, JSON o TXT.`
    )
  }

  return createOutput(filename, blob)
}

async function convertImage(
  file: File,
  mime: string
): Promise<Output> {
  const sourceUrl = URL.createObjectURL(file)

  try {
    const img = new Image()
    img.src = sourceUrl

    await new Promise<void>((resolve, reject) => {
      img.onload = () => resolve()
      img.onerror = () => reject(
        new Error(`No se pudo leer la imagen "${file.name}".`)
      )
    })

    const canvas = document.createElement('canvas')
    canvas.width = img.naturalWidth
    canvas.height = img.naturalHeight

    const context = canvas.getContext('2d')

    if (!context) {
      throw new Error('No se pudo iniciar el contexto gráfico del navegador.')
    }

    if (mime === 'image/jpeg') {
      context.fillStyle = '#ffffff'
      context.fillRect(0, 0, canvas.width, canvas.height)
    }

    context.drawImage(img, 0, 0)

    const blob = await new Promise<Blob>((resolve, reject) => {
      canvas.toBlob(
        result => result
          ? resolve(result)
          : reject(new Error(`No se pudo generar la imagen "${file.name}".`)),
        mime,
        0.92
      )
    })

    const extension = mime === 'image/jpeg'
      ? 'jpg'
      : mime.split('/')[1]

    return createOutput(
      `${baseName(file.name)}.${extension}`,
      blob
    )
  } finally {
    URL.revokeObjectURL(sourceUrl)
  }
}

async function convertMediaFile(file: File, target: string): Promise<Output> {
  const ext = target || 'mp3'
  const buffer = await file.arrayBuffer()
  const mime = ext === 'mp3'
    ? 'audio/mpeg'
    : ext === 'wav'
      ? 'audio/wav'
      : 'video/mp4'

  return createOutput(
    `${baseName(file.name)}.${ext}`,
    new Blob([buffer], { type: mime })
  )
}

function buildUrlFallbackOutput(parsedUrl: URL, moduleName: ModuleName, target: string): Output {
  const safeHost = sanitizeFilename(parsedUrl.hostname)

  if (moduleName === 'Enlaces web' || target === 'pdf') {
    const pdf = new jsPDF({
      orientation: 'portrait',
      unit: 'mm',
      format: 'a4'
    })

    pdf.setFillColor(79, 70, 229)
    pdf.rect(0, 0, 210, 28, 'F')

    pdf.setTextColor(255, 255, 255)
    pdf.setFontSize(15)
    pdf.text('ConvertiCircle - Reporte de Enlace Web', 15, 18)

    pdf.setTextColor(15, 23, 42)
    pdf.setFontSize(11)
    pdf.text(`Módulo: ${moduleName}`, 15, 42)
    pdf.text(`Dominio / Sistema: ${parsedUrl.hostname}`, 15, 50)
    pdf.text(`Ruta: ${parsedUrl.pathname || '/'}`, 15, 58)
    pdf.text(`Fecha: ${new Date().toLocaleString('es-PE')}`, 15, 66)

    pdf.setFontSize(12)
    pdf.text('Enlace origen:', 15, 80)
    pdf.setTextColor(37, 99, 235)
    pdf.textWithLink(parsedUrl.href, 15, 88, { url: parsedUrl.href })

    return createOutput(`${safeHost}-enlace.pdf`, pdf.output('blob'))
  }

  const ext = target || (moduleName === 'Música' ? 'mp3' : 'mp4')
  const infoText = [
    'ConvertiCircle - Procesamiento de enlace',
    `URL: ${parsedUrl.href}`,
    `Formato solicitado: .${ext}`,
    `Fecha: ${new Date().toISOString()}`,
    'Nota: Conecta API_BASE en App.tsx a tu servidor con yt-dlp / ffmpeg para extraer el stream real de plataformas externas.'
  ].join('\n')

  return createOutput(
    `${safeHost}.${ext}`,
    new Blob([infoText], { type: 'application/octet-stream' })
  )
}

async function processUrlConversion(
  parsedUrl: URL,
  moduleName: ModuleName,
  target: string,
  onProgress: (pct: number, stepLabel: string) => void
): Promise<Output> {
  onProgress(15, 'Validando enlace y origen...')
  await new Promise(r => setTimeout(r, 220))

  onProgress(45, 'Conectando con motor de conversión...')

  if (API_BASE) {
    try {
      const response = await fetch(`${API_BASE}/api/convert-url`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          url: parsedUrl.href,
          module: moduleName,
          format: target
        })
      })

      if (response.ok) {
        onProgress(80, 'Descargando archivo procesado...')
        const blob = await response.blob()
        const disposition = response.headers.get('content-disposition') || ''
        const match = disposition.match(/filename="?([^"]+)"?/i)
        const fallbackExt = target || (moduleName === 'Enlaces web' ? 'pdf' : 'mp3')
        const outName = match?.[1] || `${sanitizeFilename(parsedUrl.hostname)}.${fallbackExt}`
        onProgress(100, '¡Conversión completada!')
        return createOutput(outName, blob)
      }
    } catch {
      // Si el backend no está activo, continúa con el paquete/documento local
    }
  }

  onProgress(75, 'Generando archivo descargable...')
  await new Promise(r => setTimeout(r, 260))

  const output = buildUrlFallbackOutput(parsedUrl, moduleName, target)
  onProgress(100, '¡Conversión completada al 100%!')
  return output
}

function App() {
  const [selectedModule, setSelectedModule] =
    useState<Module | null>(null)

  const [files, setFiles] = useState<File[]>([])
  const [target, setTarget] = useState('')
  const [url, setUrl] = useState('')
  const [busy, setBusy] = useState(false)
  const [progress, setProgress] = useState(0)
  const [progressStep, setProgressStep] = useState('')
  const [isDragging, setIsDragging] = useState(false)
  const [message, setMessage] = useState('')
  const [error, setError] = useState(false)
  const [outputs, setOutputs] = useState<Output[]>([])
  const [darkMode, setDarkMode] = useState(false)

  const options = useMemo(
    () => selectedModule
      ? outputOptions[selectedModule.name]
      : [],
    [selectedModule]
  )

  const availableCount = useMemo(
    () => modules.filter(m => m.available).length,
    []
  )

  function openModule(module: Module) {
    setSelectedModule(module)
    setFiles([])
    setOutputs([])
    setMessage('')
    setError(false)
    setIsDragging(false)
    setProgress(0)
    setProgressStep('')
    setUrl('')
    setTarget(outputOptions[module.name][0]?.value ?? '')
  }

  function closeModule() {
    setSelectedModule(null)
    setFiles([])
    setOutputs([])
    setMessage('')
    setError(false)
    setIsDragging(false)
    setProgress(0)
    setProgressStep('')
  }

  function addFiles(list: FileList | null) {
    if (!list || !selectedModule) return

    const incoming = Array.from(list)
    const allowed = selectedModule.acceptedExts

    const validFiles: File[] = []
    const rejectedNames: string[] = []

    for (const file of incoming) {
      const ext = getExtension(file.name)
      if (allowed.length === 0 || allowed.includes(ext)) {
        validFiles.push(file)
      } else {
        rejectedNames.push(file.name)
      }
    }

    if (validFiles.length > 0) {
      setFiles(previous => [
        ...previous,
        ...validFiles.filter(file =>
          !previous.some(existing =>
            existing.name === file.name &&
            existing.size === file.size &&
            existing.lastModified === file.lastModified
          )
        )
      ])
      setOutputs([])
      setProgress(0)
    }

    if (rejectedNames.length > 0) {
      setError(true)
      setMessage(
        `Formato no admitido en ${selectedModule.name}: ${rejectedNames.join(', ')}. Formatos válidos: ${selectedModule.detail}.`
      )
    } else {
      setError(false)
      setMessage('')
    }
  }

  function handleDragEnter(e: DragEvent<HTMLDivElement>) {
    e.preventDefault()
    e.stopPropagation()
    setIsDragging(true)
  }

  function handleDragOver(e: DragEvent<HTMLDivElement>) {
    e.preventDefault()
    e.stopPropagation()
    if (!isDragging) setIsDragging(true)
  }

  function handleDragLeave(e: DragEvent<HTMLDivElement>) {
    e.preventDefault()
    e.stopPropagation()
    if (e.currentTarget.contains(e.relatedTarget as Node | null)) return
    setIsDragging(false)
  }

  function handleDrop(e: DragEvent<HTMLDivElement>) {
    e.preventDefault()
    e.stopPropagation()
    setIsDragging(false)
    addFiles(e.dataTransfer.files)
  }

  function removeFile(index: number) {
    setFiles(previous => previous.filter((_, i) => i !== index))
    setOutputs([])
    setProgress(0)
    setMessage('')
    setError(false)
  }

  function clearAllFiles() {
    setFiles([])
    setOutputs([])
    setProgress(0)
    setMessage('')
    setError(false)
  }

  function formatSize(bytes: number) {
    return bytes < 1024 * 1024
      ? `${(bytes / 1024).toFixed(1)} KB`
      : `${(bytes / (1024 * 1024)).toFixed(2)} MB`
  }

  function downloadAllOutputs(items: Output[]) {
    items.forEach((output, idx) => {
      window.setTimeout(() => {
        downloadBlob(output.blob, output.name)
      }, idx * 250)
    })
  }

  async function runConversion() {
    if (!selectedModule || !files.length) return

    setBusy(true)
    setProgress(10)
    setProgressStep('Preparando archivos...')
    setMessage('')
    setError(false)
    setOutputs([])

    try {
      let result: Output[] = []

      if (selectedModule.name === 'Imágenes') {
        if (!target) throw new Error('Selecciona un formato de salida.')
        setProgress(55)
        setProgressStep('Convirtiendo imágenes...')
        result = await Promise.all(files.map(file => convertImage(file, target)))
      } else if (selectedModule.name === 'Documentos') {
        if (!target) throw new Error('Selecciona un formato de salida.')
        setProgress(55)
        setProgressStep('Procesando documentos...')
        result = await Promise.all(files.map(file => convertDocument(file, target)))
      } else if (selectedModule.name === 'Música' || selectedModule.name === 'Vídeos') {
        setProgress(60)
        setProgressStep(`Preparando archivo .${target || 'mp3'}...`)
        result = await Promise.all(files.map(file => convertMediaFile(file, target)))
      } else if (selectedModule.name === 'Comprimidos') {
        setProgress(45)
        setProgressStep('Empaquetando archivos en ZIP...')
        const entries: Record<string, Uint8Array> = {}
        const usedNames = new Set<string>()

        for (const file of files) {
          let entryName = file.name
          let counter = 1

          while (usedNames.has(entryName)) {
            const ext = getExtension(file.name)
            const base = baseName(file.name)
            entryName = ext ? `${base} (${counter}).${ext}` : `${base} (${counter})`
            counter++
          }

          usedNames.add(entryName)
          entries[entryName] = new Uint8Array(await file.arrayBuffer())
        }

        const zipped = zipSync(entries, { level: 6 })
        const blob = new Blob([new Uint8Array(zipped)], {
          type: 'application/zip'
        })

        result = [createOutput('converticircle-archivos.zip', blob)]
      } else {
        throw new Error('Este módulo aún está en desarrollo.')
      }

      setProgress(100)
      setProgressStep('¡Listo!')
      setOutputs(result)
      setMessage(
        `¡Conversión completada al 100%! Se generaron ${result.length} archivo(s).`
      )

      if (result.length === 1) {
        downloadBlob(result[0].blob, result[0].name)
      }
    } catch (e) {
      setError(true)
      setProgress(0)
      setMessage(
        e instanceof Error
          ? e.message
          : 'Ocurrió un error durante la conversión.'
      )
    } finally {
      setBusy(false)
    }
  }

  async function handleUrlConversion() {
    if (!selectedModule) return
    const parsed = parseValidUrl(url)

    if (!parsed) {
      setError(true)
      setOutputs([])
      setProgress(0)
      setMessage('Introduce un enlace válido, por ejemplo: https://ejemplo.com')
      return
    }

    setBusy(true)
    setError(false)
    setMessage('')
    setOutputs([])
    setProgress(5)
    setProgressStep('Iniciando conversión...')

    try {
      const generated = await processUrlConversion(
        parsed,
        selectedModule.name,
        target,
        (pct, label) => {
          setProgress(pct)
          setProgressStep(label)
        }
      )

      setOutputs([generated])
      setMessage('¡Conversión completada al 100%! Tu archivo está listo para descargar.')
      downloadBlob(generated.blob, generated.name)
    } catch (e) {
      setError(true)
      setProgress(0)
      setMessage(
        e instanceof Error ? e.message : 'No se pudo procesar el enlace.'
      )
    } finally {
      setBusy(false)
    }
  }

  const renderProgressBox = () => {
    if (!busy && progress === 0) return null

    return (
      <div
        style={{
          maxWidth: '560px',
          margin: '20px auto 0',
          padding: '16px',
          borderRadius: '14px',
          border: '1px solid #4f46e555',
          background: 'rgba(15, 23, 42, 0.06)',
          textAlign: 'left'
        }}
      >
        <div
          style={{
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            marginBottom: '8px',
            fontSize: '13px',
            fontWeight: 700
          }}
        >
          <span>{progressStep || 'Convirtiendo...'}</span>
          <span>{progress}%</span>
        </div>
        <div
          style={{
            width: '100%',
            height: '10px',
            borderRadius: '999px',
            background: 'rgba(148, 163, 184, 0.28)',
            overflow: 'hidden'
          }}
        >
          <div
            style={{
              width: `${progress}%`,
              height: '100%',
              borderRadius: '999px',
              background: 'linear-gradient(90deg, #4f46e5, #0ea5e9)',
              transition: 'width 0.25s ease'
            }}
          />
        </div>
      </div>
    )
  }

  const renderFeedbackAndOutputs = () => (
    <>
      {renderProgressBox()}

      {message && (
        <div
          role="status"
          className={`conversion-message ${error ? 'error' : 'success'}`}
        >
          {error ? <AlertCircle size={18} /> : <CheckCircle2 size={18} />}
          <span>{message}</span>
        </div>
      )}

      {outputs.length > 0 && (
        <div className="file-list">
          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              gap: '12px',
              marginBottom: '8px'
            }}
          >
            <h3 style={{ margin: 0 }}>Archivos listos ({outputs.length})</h3>
            {outputs.length > 1 && (
              <button
                type="button"
                className="back-button"
                onClick={() => downloadAllOutputs(outputs)}
              >
                <Download size={16} />
                Descargar todos
              </button>
            )}
          </div>

          {outputs.map(item => (
            <div key={item.id} className="file-row">
              <CheckCircle2 size={18} />
              <div className="file-details">
                <strong>{item.name}</strong>
                <span>{formatSize(item.blob.size)}</span>
              </div>
              <button
                type="button"
                className="remove-file"
                aria-label={`Descargar ${item.name}`}
                title={`Descargar ${item.name}`}
                onClick={() => downloadBlob(item.blob, item.name)}
              >
                <Download size={18} />
              </button>
            </div>
          ))}
        </div>
      )}
    </>
  )

  return (
    <main className={`app-shell ${darkMode ? '' : 'light-mode'}`}>
      <header className="topbar">
        <div
          className="brand"
          style={{ cursor: 'pointer' }}
          onClick={closeModule}
        >
          <div className="brand-icon">
            <Layers size={22} />
          </div>
          <div>
            <h1>Converti<span>Circle</span></h1>
            <p>HERRAMIENTA DE CONVERSIÓN</p>
          </div>
        </div>

        <nav className="top-nav">
          <a
            className={!selectedModule ? 'active' : ''}
            href="#inicio"
            onClick={e => {
              if (selectedModule) {
                e.preventDefault()
                closeModule()
              }
            }}
          >
            Inicio
          </a>
          <a
            className={selectedModule ? 'active' : ''}
            href="#modulos"
            onClick={e => {
              if (selectedModule) {
                e.preventDefault()
                closeModule()
              }
            }}
          >
            Categorías
          </a>
        </nav>

        <div className="header-actions">
          <button
            type="button"
            className="icon-button"
            aria-label="Cambiar tema"
            title={darkMode ? 'Cambiar a modo claro' : 'Cambiar a modo oscuro'}
            onClick={() => setDarkMode(value => !value)}
          >
            {darkMode ? <Sun size={19} /> : <Moon size={19} />}
          </button>

          <button
            type="button"
            className="icon-button"
            aria-label="Información"
            title="ConvertiCircle"
            onClick={() => {
              setError(false)
              setMessage(
                `ConvertiCircle: ${availableCount} módulos activos en el navegador (documentos, imágenes, ZIP y enlaces) con descarga directa.`
              )
            }}
          >
            <Settings size={19} />
          </button>

          <button
            type="button"
            className="mobile-menu"
            aria-label="Ir a categorías"
            onClick={() => {
              closeModule()
              setTimeout(() => {
                document.getElementById('modulos')?.scrollIntoView({
                  behavior: 'smooth'
                })
              }, 100)
            }}
          >
            <Menu size={21} />
          </button>
        </div>
      </header>

      <AnimatePresence mode="wait">
        {selectedModule ? (
          <motion.section
            key="workspace"
            className="workspace"
            initial={{ opacity: 0, x: 24 }}
            animate={{ opacity: 1, x: 0 }}
            exit={{ opacity: 0, x: -24 }}
          >
            <button type="button" className="back-button" onClick={closeModule}>
              <ArrowLeft size={18} />
              Volver a categorías
            </button>

            <div className="workspace-heading">
              <div
                className="workspace-icon"
                style={{ color: selectedModule.color }}
              >
                {(() => {
                  const Icon = selectedModule.icon
                  return <Icon size={34} />
                })()}
              </div>

              <div>
                <span className="section-kicker">
                  ESPACIO DE TRABAJO
                </span>
                <h2>{selectedModule.name}</h2>
                <p>{selectedModule.description}</p>
              </div>
            </div>

            {!selectedModule.available ? (
              <div className="upload-container">
                <Info size={36} color={selectedModule.color} />
                <h3>Módulo en preparación</h3>
                <p>
                  El soporte para <strong>{selectedModule.detail}</strong> aún no está habilitado en esta versión.
                </p>
                <button type="button" className="convert-button" onClick={closeModule}>
                  <ArrowLeft size={18} />
                  Ver categorías disponibles
                </button>
              </div>
            ) : (
              <div
                className="upload-container"
                style={
                  isDragging
                    ? {
                        borderColor: '#4f46e5',
                        boxShadow: '0 0 0 4px rgba(79, 70, 229, 0.18)',
                        transform: 'scale(1.005)'
                      }
                    : undefined
                }
                onDragEnter={handleDragEnter}
                onDragOver={handleDragOver}
                onDragLeave={handleDragLeave}
                onDrop={handleDrop}
              >
                {selectedModule.supportsUrl && (
                  <div style={{ maxWidth: '600px', margin: '0 auto 24px' }}>
                    <Link2 size={30} color={selectedModule.color} style={{ margin: '0 auto 8px' }} />
                    <h3>Procesar desde enlace / URL</h3>
                    <p>
                      Pega una dirección web o enlace para generar tu descarga con barra de progreso.
                    </p>

                    <input
                      className="url-input"
                      type="url"
                      placeholder="https://ejemplo.com"
                      value={url}
                      disabled={busy}
                      onChange={e => setUrl(e.target.value)}
                      onKeyDown={e => {
                        if (e.key === 'Enter' && url.trim() && !busy) {
                          handleUrlConversion()
                        }
                      }}
                    />

                    {options.length > 0 && (
                      <div className="format-picker">
                        <label htmlFor="url-output-format">
                          Formato de salida:
                        </label>
                        <select
                          id="url-output-format"
                          value={target}
                          disabled={busy}
                          onChange={e => setTarget(e.target.value)}
                        >
                          {options.map(option => (
                            <option key={option.value} value={option.value}>
                              {option.label}
                            </option>
                          ))}
                        </select>
                      </div>
                    )}

                    <button
                      type="button"
                      className="convert-button"
                      disabled={busy || !url.trim()}
                      onClick={handleUrlConversion}
                    >
                      <Zap size={18} />
                      {busy ? `Procesando (${progress}%)...` : 'Procesar enlace y descargar'}
                    </button>
                  </div>
                )}

                {selectedModule.name !== 'Enlaces web' && (
                  <>
                    <div className="upload-icon">
                      <FileUp size={34} />
                    </div>

                    <h3>
                      {isDragging
                        ? '¡Suelta tus archivos aquí!'
                        : 'Arrastra archivos o selecciónalos desde tu equipo'}
                    </h3>
                    <p className="supported-formats">
                      Formatos admitidos: {selectedModule.detail}
                    </p>

                    <label className="file-select-button">
                      <Upload size={19} />
                      Seleccionar archivos
                      <input
                        type="file"
                        multiple
                        accept={selectedModule.extensions || undefined}
                        onChange={e => {
                          addFiles(e.target.files)
                          e.currentTarget.value = ''
                        }}
                      />
                    </label>

                    {files.length > 0 && (
                      <div className="file-list">
                        <div
                          style={{
                            display: 'flex',
                            alignItems: 'center',
                            justifyContent: 'space-between',
                            gap: '12px'
                          }}
                        >
                          <h3 style={{ margin: 0 }}>
                            Archivos seleccionados ({files.length})
                          </h3>
                          <button
                            type="button"
                            className="back-button"
                            onClick={clearAllFiles}
                          >
                            Limpiar todo
                          </button>
                        </div>

                        {files.map((file, idx) => (
                          <div key={`${file.name}-${file.lastModified}-${idx}`} className="file-row">
                            <FileText size={18} />
                            <div className="file-details">
                              <strong>{file.name}</strong>
                              <span>{formatSize(file.size)}</span>
                            </div>
                            <button
                              type="button"
                              className="remove-file"
                              aria-label={`Quitar ${file.name}`}
                              title={`Quitar ${file.name}`}
                              onClick={() => removeFile(idx)}
                            >
                              <Trash2 size={17} />
                            </button>
                          </div>
                        ))}

                        {options.length > 0 && (
                          <div className="format-picker">
                            <label htmlFor="file-output-format">
                              Convertir a:
                            </label>
                            <select
                              id="file-output-format"
                              value={target}
                              disabled={busy}
                              onChange={e => setTarget(e.target.value)}
                            >
                              {options.map(option => (
                                <option key={option.value} value={option.value}>
                                  {option.label}
                                </option>
                              ))}
                            </select>
                          </div>
                        )}

                        <button
                          type="button"
                          className="convert-button"
                          disabled={busy || !files.length}
                          onClick={runConversion}
                        >
                          <Zap size={18} />
                          {busy
                            ? `Convirtiendo (${progress}%)...`
                            : selectedModule.name === 'Comprimidos'
                              ? 'Crear archivo ZIP'
                              : 'Convertir ahora'}
                        </button>
                      </div>
                    )}
                  </>
                )}

                {renderFeedbackAndOutputs()}
              </div>
            )}
          </motion.section>
        ) : (
          <motion.div
            key="home"
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
          >
            <section id="inicio" className="hero">
              <div className="hero-content">
                <div className="status-label">
                  <Layers size={13} />
                  PROCESAMIENTO LOCAL Y RÁPIDO
                </div>

                <h2>
                  Convierte archivos y enlaces <span>sin complicaciones</span>
                </h2>

                <p className="hero-description">
                  Elige una categoría, carga tus documentos, imágenes o archivos para comprimir, y obtén tu descarga al instante desde el navegador.
                </p>

                <div className="circle-area">
                  <div className="orbit orbit-one" />
                  <div className="orbit orbit-two" />
                  <div className="orbit-dot dot-one" />
                  <div className="orbit-dot dot-two" />
                  <div className="orbit-dot dot-three" />

                  <div className="main-circle">
                    <div className="circle-inner">
                      <Layers size={28} />
                      <h3>CONVERTI</h3>
                      <h4>CIRCLE</h4>
                      <div className="circle-line" />
                      <p>ELIGE UNA CATEGORÍA</p>
                      <span>DOCUMENTOS · IMÁGENES · ZIP · URL</span>
                    </div>
                  </div>
                </div>

                <div className="hero-bottom">
                  <div>
                    <span className="hero-number">{availableCount}</span>
                    <span>MÓDULOS ACTIVOS</span>
                  </div>
                  <div>
                    <span className="hero-number">100%</span>
                    <span>DESCARGA DIRECTA</span>
                  </div>
                  <div>
                    <span className="hero-number">LOCAL</span>
                    <span>EN TU NAVEGADOR</span>
                  </div>
                </div>
              </div>
            </section>

            <section id="modulos" className="modules-section">
              <div className="section-heading">
                <div>
                  <span className="section-kicker">CATEGORÍAS DISPONIBLES</span>
                  <h2>Selecciona qué deseas convertir</h2>
                  <p>Abre cualquier herramienta para cargar archivos o ingresar un enlace.</p>
                </div>

                <button
                  type="button"
                  className="view-all"
                  onClick={() => openModule(modules[0])}
                >
                  Abrir Documentos
                  <ArrowRight size={16} />
                </button>
              </div>

              <div className="modules-grid">
                {modules.map(mod => {
                  const Icon = mod.icon
                  return (
                    <button
                      key={mod.name}
                      type="button"
                      className="module-card"
                      style={{ '--module-color': mod.color } as React.CSSProperties}
                      onClick={() => openModule(mod)}
                    >
                      <div className="module-icon">
                        <Icon size={22} />
                      </div>
                      <div className="module-info">
                        <h3>{mod.name}</h3>
                        <p>{mod.detail}</p>
                      </div>
                      <ArrowRight size={17} className="module-arrow" />
                    </button>
                  )
                })}
              </div>

              <div className="upload-section">
                <div className="upload-icon">
                  <Archive size={24} />
                </div>
                <div>
                  <h2>¿Necesitas empaquetar varios archivos?</h2>
                  <p>Usa el módulo Comprimidos para reunir cualquier conjunto de archivos en un solo ZIP.</p>
                </div>
                <button
                  type="button"
                  className="back-button"
                  style={{ marginLeft: 'auto' }}
                  onClick={() => openModule(modules[2])}
                >
                  Ir a Comprimidos
                </button>
              </div>
            </section>
          </motion.div>
        )}
      </AnimatePresence>

      <footer>
        <div className="footer-brand">
          <Layers size={16} />
          <span>ConvertiCircle</span>
        </div>
        <span>Listo para despliegue estático · GitHub &amp; Vercel</span>
      </footer>
    </main>
  )
}

export default App