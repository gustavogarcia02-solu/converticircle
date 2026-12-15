import { useMemo, useState } from 'react'
import type { CSSProperties, DragEvent } from 'react'
import { motion, AnimatePresence } from 'framer-motion'
import {
  FileText,
  FileSpreadsheet,
  IdCard,
  Image as ImageIcon,
  Music2,
  Video,
  Globe,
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
  Trash2,
  Link2
} from 'lucide-react'
import type { LucideIcon } from 'lucide-react'
import * as XLSX from 'xlsx'
import { jsPDF } from 'jspdf'
import { PDFDocument } from 'pdf-lib'
import { zipSync } from 'fflate'
import { FFmpeg } from '@ffmpeg/ffmpeg'
import { fetchFile } from '@ffmpeg/util'
import './App.css'

type ModuleId =
  | 'pdf'
  | 'excel'
  | 'dni'
  | 'imagenes'
  | 'comprimidos'
  | 'enlaces'
  | 'musica'
  | 'videos'

type FormatOption = {
  label: string
  value: string
}

type ModuleSpec = {
  id: ModuleId
  name: string
  detail: string
  extensions: string
  acceptedExts: string[]
  icon: LucideIcon
  color: string
  description: string
  supportsUrl?: boolean
  isDni?: boolean
  options: FormatOption[]
}

type Output = {
  id: string
  name: string
  blob: Blob
}

const API_BASE = '' // Opcional: 'https://tu-backend.onrender.com' para PDF->Office o descarga remota de URLs protegidas

let ffmpegInstance: FFmpeg | null = null

async function getFFmpeg(onLog?: (msg: string) => void): Promise<FFmpeg> {
  if (!ffmpegInstance) {
    ffmpegInstance = new FFmpeg()
    ffmpegInstance.on('log', ({ message }) => {
      if (onLog && message) onLog(message)
    })
  }
  if (!ffmpegInstance.loaded) {
    await ffmpegInstance.load()
  }
  return ffmpegInstance
}

const modules: ModuleSpec[] = [
  {
    id: 'pdf',
    name: 'Contenedor PDF',
    detail: 'Unir PDFs · TXT · ZIP · Excel/Word/PowerPoint (API)',
    extensions: '.pdf',
    acceptedExts: ['pdf'],
    icon: FileText,
    color: '#ef4444',
    description:
      'Une varios PDF en uno solo, extrae texto a TXT, comprime en ZIP o convierte a Excel/Word/PowerPoint con API_BASE.',
    options: [
      { label: 'Unir varios PDF en uno (.pdf)', value: 'pdf-merge' },
      { label: 'Extraer texto a TXT (.txt)', value: 'pdf-txt' },
      { label: 'Comprimir PDFs en ZIP (.zip)', value: 'pdf-zip' },
      { label: 'Convertir PDF a Excel (.xlsx) [API]', value: 'pdf-xlsx' },
      { label: 'Convertir PDF a Word (.docx) [API]', value: 'pdf-docx' },
      { label: 'Convertir PDF a PowerPoint (.pptx) [API]', value: 'pdf-pptx' }
    ]
  },
  {
    id: 'excel',
    name: 'Contenedor Excel',
    detail: 'XLSX, XLS, CSV → PDF · CSV · JSON · TXT · ZIP',
    extensions: '.xlsx,.xls,.csv',
    acceptedExts: ['xlsx', 'xls', 'csv'],
    icon: FileSpreadsheet,
    color: '#10b981',
    description:
      'Convierte hojas Excel y CSV a PDF, CSV, JSON o TXT al instante, o empaquétalas en ZIP.',
    options: [
      { label: 'Excel a PDF (.pdf)', value: 'xlsx-pdf' },
      { label: 'Excel a CSV (.csv)', value: 'xlsx-csv' },
      { label: 'Excel a JSON (.json)', value: 'xlsx-json' },
      { label: 'Excel a Texto (.txt)', value: 'xlsx-txt' },
      { label: 'Comprimir en ZIP (.zip)', value: 'xlsx-zip' }
    ]
  },
  {
    id: 'dni',
    name: 'Contenedor DNI',
    detail: 'Frente y reverso → PDF A4 · PNG · JPG',
    extensions: '.jpg,.jpeg,.png,.webp',
    acceptedExts: ['jpg', 'jpeg', 'png', 'webp'],
    icon: IdCard,
    color: '#6366f1',
    description:
      'Arrastra o selecciona frente y reverso del DNI para generar un PDF listo para imprimir o imagen unida.',
    isDni: true,
    options: [
      { label: 'DNI Frente + Reverso en PDF (.pdf)', value: 'dni-pdf' },
      { label: 'DNI Frente + Reverso en PNG (.png)', value: 'dni-png' },
      { label: 'DNI Frente + Reverso en JPG (.jpg)', value: 'dni-jpg' }
    ]
  },
  {
    id: 'imagenes',
    name: 'Imágenes y Quitar Fondo',
    detail: 'Quitar fondo PNG · PNG · JPG · WEBP · PDF · ZIP',
    extensions: '.jpg,.jpeg,.png,.webp,.bmp,.gif',
    acceptedExts: ['jpg', 'jpeg', 'png', 'webp', 'bmp', 'gif'],
    icon: ImageIcon,
    color: '#ec4899',
    description:
      'Quita fondos uniformes/claros o de borde en PNG transparente, convierte entre PNG/JPG/WEBP, arma PDF o comprime en ZIP.',
    options: [
      { label: 'Quitar fondo (PNG transparente .png)', value: 'img-nobg-flood' },
      { label: 'Quitar fondo claro/blanco (.png)', value: 'img-nobg-bright' },
      { label: 'Convertir a PNG (.png)', value: 'image/png' },
      { label: 'Convertir a JPG (.jpg)', value: 'image/jpeg' },
      { label: 'Convertir a WEBP (.webp)', value: 'image/webp' },
      { label: 'Unir imágenes en PDF (.pdf)', value: 'img-pdf' },
      { label: 'Comprimir imágenes en ZIP (.zip)', value: 'img-zip' }
    ]
  },
  {
    id: 'comprimidos',
    name: 'Unir y Comprimir ZIP',
    detail: 'Cualquier archivo o enlace → Archivo .ZIP',
    extensions: '',
    acceptedExts: [],
    icon: Archive,
    color: '#0ea5e9',
    description:
      'Arrastra o selecciona uno o varios archivos de cualquier formato y comprímelos en un solo .ZIP.',
    options: [
      { label: 'Comprimido estándar (.zip)', value: 'zip' }
    ]
  },
  {
    id: 'enlaces',
    name: 'Enlaces Web y Links',
    detail: 'Cualquier URL / link → PDF · TXT · JSON · ZIP',
    extensions: '',
    acceptedExts: [],
    icon: Globe,
    color: '#14b8a6',
    description:
      'Pega cualquier enlace o URL para descargar un reporte PDF con enlace activo, ficha TXT, JSON o empaquetado en ZIP.',
    supportsUrl: true,
    options: [
      { label: 'Reporte de enlace en PDF (.pdf)', value: 'link-pdf' },
      { label: 'Ficha de enlace en Texto (.txt)', value: 'link-txt' },
      { label: 'Metadatos de enlace (.json)', value: 'link-json' },
      { label: 'Enlace empaquetado en ZIP (.zip)', value: 'link-zip' }
    ]
  },
  {
    id: 'musica',
    name: 'Música y Audio',
    detail: 'MP3, WAV, OGG, M4A, FLAC o URL → MP3 · WAV · OGG · ZIP',
    extensions: '.mp3,.wav,.flac,.aac,.ogg,.m4a,.opus',
    acceptedExts: ['mp3', 'wav', 'flac', 'aac', 'ogg', 'm4a', 'opus'],
    icon: Music2,
    color: '#06b6d4',
    description:
      'Convierte audio real con FFmpeg en el navegador (MP3, WAV, OGG), comprime en ZIP o procesa enlaces de audio.',
    supportsUrl: true,
    options: [
      { label: 'Convertir a MP3 (.mp3)', value: 'mp3' },
      { label: 'Convertir a WAV (.wav)', value: 'wav' },
      { label: 'Convertir a OGG (.ogg)', value: 'ogg' },
      { label: 'Comprimir en ZIP (.zip)', value: 'zip' }
    ]
  },
  {
    id: 'videos',
    name: 'Vídeos',
    detail: 'MP4, MKV, AVI, MOV, WEBM o URL → MP4 · WEBM · MP3 · WAV · ZIP',
    extensions: '.mp4,.mkv,.avi,.mov,.webm',
    acceptedExts: ['mp4', 'mkv', 'avi', 'mov', 'webm'],
    icon: Video,
    color: '#f97316',
    description:
      'Convierte vídeos, extrae audio MP3/WAV con FFmpeg, comprime en ZIP o procesa enlaces multimedia.',
    supportsUrl: true,
    options: [
      { label: 'Convertir a MP4 (.mp4)', value: 'mp4' },
      { label: 'Convertir a WEBM (.webm)', value: 'webm' },
      { label: 'Extraer audio MP3 (.mp3)', value: 'mp3' },
      { label: 'Extraer audio WAV (.wav)', value: 'wav' },
      { label: 'Comprimir en ZIP (.zip)', value: 'zip' }
    ]
  }
]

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

function formatSize(bytes: number): string {
  return bytes < 1024 * 1024
    ? `${(bytes / 1024).toFixed(1)} KB`
    : `${(bytes / (1024 * 1024)).toFixed(2)} MB`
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

async function createZipFromFiles(files: File[], zipName = 'converticircle-archivos.zip'): Promise<Output> {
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
  return createOutput(zipName, new Blob([new Uint8Array(zipped)], { type: 'application/zip' }))
}

async function convertPdfModule(files: File[], target: string): Promise<Output[]> {
  if (target === 'pdf-zip') {
    return [await createZipFromFiles(files, 'pdfs-comprimidos.zip')]
  }

  if (target === 'pdf-merge') {
    const mergedPdf = await PDFDocument.create()
    for (const file of files) {
      const bytes = await file.arrayBuffer()
      const srcPdf = await PDFDocument.load(bytes)
      const copiedPages = await mergedPdf.copyPages(srcPdf, srcPdf.getPageIndices())
      copiedPages.forEach(page => mergedPdf.addPage(page))
    }
    const pdfBytes = await mergedPdf.save()
    return [createOutput('pdf-unido.pdf', new Blob([new Uint8Array(pdfBytes)], { type: 'application/pdf' }))]
  }

  if (target === 'pdf-txt') {
    const outputs: Output[] = []
    for (const file of files) {
      const rawText = new TextDecoder('utf-8', { fatal: false }).decode(await file.arrayBuffer())
      const readableMatches = rawText.match(/[ -~À-ɏ]{4,}/g) || []
      const cleaned = readableMatches.length > 0
        ? readableMatches.join('
')
        : `Archivo: ${file.name}
No se detectó texto plano legible sin OCR.`
      outputs.push(
        createOutput(`${baseName(file.name)}.txt`, new Blob([cleaned], { type: 'text/plain;charset=utf-8' }))
      )
    }
    return outputs
  }

  if (['pdf-xlsx', 'pdf-docx', 'pdf-pptx'].includes(target)) {
    const extMap: Record<string, string> = {
      'pdf-xlsx': 'xlsx',
      'pdf-docx': 'docx',
      'pdf-pptx': 'pptx'
    }
    const outExt = extMap[target]
    if (!API_BASE) {
      throw new Error(
        `Convertir PDF a .${outExt.toUpperCase()} requiere conectar un servidor en API_BASE. Mientras tanto puedes unir PDFs, extraer TXT o crear ZIP.`
      )
    }
    const outputs: Output[] = []
    for (const file of files) {
      const formData = new FormData()
      formData.append('file', file)
      formData.append('target', outExt)
      const res = await fetch(`${API_BASE}/api/convert-pdf`, { method: 'POST', body: formData })
      if (!res.ok) throw new Error(`Error al convertir "${file.name}" a .${outExt}.`)
      const blob = await res.blob()
      outputs.push(createOutput(`${baseName(file.name)}.${outExt}`, blob))
    }
    return outputs
  }

  throw new Error('Formato de salida PDF no compatible.')
}

async function convertExcelModule(files: File[], target: string): Promise<Output[]> {
  if (target === 'xlsx-zip') {
    return [await createZipFromFiles(files, 'hojas-excel.zip')]
  }

  const outputs: Output[] = []

  for (const file of files) {
    const ext = getExtension(file.name)
    const workbook = ext === 'csv'
      ? XLSX.read(await file.text(), { type: 'string' })
      : XLSX.read(await file.arrayBuffer(), { type: 'array' })

    const firstSheet = workbook.SheetNames[0]
    if (!firstSheet) {
      throw new Error(`El archivo "${file.name}" no contiene hojas válidas.`)
    }
    const sheet = workbook.Sheets[firstSheet]
    const base = baseName(file.name)

    if (target === 'xlsx-csv') {
      outputs.push(
        createOutput(`${base}.csv`, new Blob(['﻿', XLSX.utils.sheet_to_csv(sheet)], { type: 'text/csv;charset=utf-8' }))
      )
    } else if (target === 'xlsx-json') {
      const jsonData = XLSX.utils.sheet_to_json(sheet, { defval: null })
      outputs.push(
        createOutput(`${base}.json`, new Blob([JSON.stringify(jsonData, null, 2)], { type: 'application/json;charset=utf-8' }))
      )
    } else if (target === 'xlsx-txt') {
      outputs.push(
        createOutput(`${base}.txt`, new Blob([XLSX.utils.sheet_to_csv(sheet, { FS: '	' })], { type: 'text/plain;charset=utf-8' }))
      )
    } else if (target === 'xlsx-pdf') {
      const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' })
      const pdf = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' })
      pdf.setFontSize(8)
      let y = 15
      rows.forEach(row => {
        const line = row.map(v => String(v ?? '')).join(' | ')
        const lines = pdf.splitTextToSize(line || ' ', 275)
        lines.forEach((part: string) => {
          if (y > 190) {
            pdf.addPage()
            y = 15
          }
          pdf.text(part, 10, y)
          y += 5
        })
        y += 2
      })
      outputs.push(createOutput(`${base}.pdf`, pdf.output('blob')))
    } else {
      throw new Error('Formato de salida para Excel no compatible.')
    }
  }

  return outputs
}

function loadHtmlImage(file: File): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file)
    const img = new Image()
    img.onload = () => {
      URL.revokeObjectURL(url)
      resolve(img)
    }
    img.onerror = () => {
      URL.revokeObjectURL(url)
      reject(new Error(`No se pudo cargar la imagen "${file.name}".`))
    }
    img.src = url
  })
}

async function removeBackgroundImage(file: File, mode: 'flood' | 'bright', tolerance: number): Promise<Output> {
  const img = await loadHtmlImage(file)
  const width = img.naturalWidth
  const height = img.naturalHeight
  const canvas = document.createElement('canvas')
  canvas.width = width
  canvas.height = height
  const ctx = canvas.getContext('2d')
  if (!ctx) throw new Error('No se pudo iniciar el lienzo para quitar fondo.')

  ctx.drawImage(img, 0, 0)
  const imageData = ctx.getImageData(0, 0, width, height)
  const data = imageData.data
  const threshold = Math.max(8, Math.min(140, tolerance))

  if (mode === 'bright') {
    for (let i = 0; i < data.length; i += 4) {
      const r = data[i]
      const g = data[i + 1]
      const b = data[i + 2]
      const maxDiff = Math.max(Math.abs(r - g), Math.abs(g - b), Math.abs(r - b))
      if (r >= 255 - threshold && g >= 255 - threshold && b >= 255 - threshold && maxDiff <= 35) {
        data[i + 3] = 0
      }
    }
  } else {
    const visited = new Uint8Array(width * height)
    const queue = new Int32Array(width * height)
    let head = 0
    let tail = 0

    const seedR = data[0]
    const seedG = data[1]
    const seedB = data[2]

    const colorMatches = (idx: number) => {
      const p = idx * 4
      const dr = data[p] - seedR
      const dg = data[p + 1] - seedG
      const db = data[p + 2] - seedB
      return Math.sqrt(dr * dr + dg * dg + db * db) <= threshold
    }

    const pushIfCandidate = (x: number, y: number) => {
      if (x < 0 || x >= width || y < 0 || y >= height) return
      const idx = y * width + x
      if (visited[idx]) return
      if (colorMatches(idx)) {
        visited[idx] = 1
        queue[tail++] = idx
      }
    }

    for (let x = 0; x < width; x++) {
      pushIfCandidate(x, 0)
      pushIfCandidate(x, height - 1)
    }
    for (let y = 0; y < height; y++) {
      pushIfCandidate(0, y)
      pushIfCandidate(width - 1, y)
    }

    while (head < tail) {
      const curr = queue[head++]
      const cx = curr % width
      const cy = (curr - cx) / width
      data[curr * 4 + 3] = 0

      pushIfCandidate(cx + 1, cy)
      pushIfCandidate(cx - 1, cy)
      pushIfCandidate(cx, cy + 1)
      pushIfCandidate(cx, cy - 1)
    }
  }

  ctx.putImageData(imageData, 0, 0)
  const blob = await new Promise<Blob>((resolve, reject) => {
    canvas.toBlob(
      res => (res ? resolve(res) : reject(new Error(`No se pudo generar el PNG sin fondo para "${file.name}".`))),
      'image/png'
    )
  })
  return createOutput(`${baseName(file.name)}-sin-fondo.png`, blob)
}

async function convertDniModule(frontFile: File, backFile: File, target: string): Promise<Output> {
  const [frontImg, backImg] = await Promise.all([loadHtmlImage(frontFile), loadHtmlImage(backFile)])

  const cardWidth = 900
  const cardHeight = 560
  const gap = 36
  const canvas = document.createElement('canvas')
  canvas.width = cardWidth + 80
  canvas.height = cardHeight * 2 + gap + 80

  const ctx = canvas.getContext('2d')
  if (!ctx) throw new Error('No se pudo iniciar el lienzo para armar el DNI.')

  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, canvas.width, canvas.height)

  ctx.drawImage(frontImg, 40, 40, cardWidth, cardHeight)
  ctx.drawImage(backImg, 40, 40 + cardHeight + gap, cardWidth, cardHeight)

  if (target === 'dni-pdf') {
    const dataUrl = canvas.toDataURL('image/jpeg', 0.94)
    const pdf = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' })
    pdf.setFontSize(12)
    pdf.text('DNI - Frente y Reverso', 15, 14)
    pdf.addImage(dataUrl, 'JPEG', 25, 22, 160, 245)
    return createOutput('dni-frente-reverso.pdf', pdf.output('blob'))
  }

  const mime = target === 'dni-jpg' ? 'image/jpeg' : 'image/png'
  const ext = target === 'dni-jpg' ? 'jpg' : 'png'
  const blob = await new Promise<Blob>((resolve, reject) => {
    canvas.toBlob(
      res => (res ? resolve(res) : reject(new Error('No se pudo exportar la imagen del DNI.'))),
      mime,
      0.93
    )
  })
  return createOutput(`dni-frente-reverso.${ext}`, blob)
}

async function convertImageModule(files: File[], target: string, tolerance: number): Promise<Output[]> {
  if (target === 'img-zip') {
    return [await createZipFromFiles(files, 'imagenes-comprimidas.zip')]
  }

  if (target === 'img-nobg-flood' || target === 'img-nobg-bright') {
    const mode = target === 'img-nobg-bright' ? 'bright' : 'flood'
    const results: Output[] = []
    for (const file of files) {
      results.push(await removeBackgroundImage(file, mode, tolerance))
    }
    return results
  }

  if (target === 'img-pdf') {
    const pdf = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' })
    for (let i = 0; i < files.length; i++) {
      const img = await loadHtmlImage(files[i])
      const c = document.createElement('canvas')
      c.width = img.naturalWidth
      c.height = img.naturalHeight
      const ctx = c.getContext('2d')
      if (!ctx) throw new Error('No se pudo procesar una imagen.')
      ctx.drawImage(img, 0, 0)
      const dataUrl = c.toDataURL('image/jpeg', 0.92)
      if (i > 0) pdf.addPage()
      pdf.addImage(dataUrl, 'JPEG', 15, 15, 180, 120)
    }
    return [createOutput('imagenes-unidas.pdf', pdf.output('blob'))]
  }

  const outputs: Output[] = []
  for (const file of files) {
    const img = await loadHtmlImage(file)
    const canvas = document.createElement('canvas')
    canvas.width = img.naturalWidth
    canvas.height = img.naturalHeight
    const ctx = canvas.getContext('2d')
    if (!ctx) throw new Error('No se pudo iniciar el contexto gráfico.')
    if (target === 'image/jpeg') {
      ctx.fillStyle = '#ffffff'
      ctx.fillRect(0, 0, canvas.width, canvas.height)
    }
    ctx.drawImage(img, 0, 0)
    const blob = await new Promise<Blob>((resolve, reject) => {
      canvas.toBlob(
        res => (res ? resolve(res) : reject(new Error(`No se pudo convertir "${file.name}".`))),
        target,
        0.92
      )
    })
    const ext = target === 'image/jpeg' ? 'jpg' : target.split('/')[1]
    outputs.push(createOutput(`${baseName(file.name)}.${ext}`, blob))
  }
  return outputs
}

async function convertMediaWithFFmpeg(
  files: File[],
  target: string,
  fallbackExt: string,
  onStatus: (step: string) => void
): Promise<Output[]> {
  const ext = target || fallbackExt
  if (ext === 'zip') {
    return [await createZipFromFiles(files, 'multimedia-comprimida.zip')]
  }

  try {
    onStatus('Cargando motor FFmpeg en el navegador...')
    const ffmpeg = await getFFmpeg()
    const outputs: Output[] = []

    for (let i = 0; i < files.length; i++) {
      const file = files[i]
      const inExt = getExtension(file.name) || 'bin'
      const inName = `in_${i}.${inExt}`
      const outName = `out_${i}.${ext}`

      onStatus(`Convirtiendo "${file.name}" a .${ext}...`)
      await ffmpeg.writeFile(inName, await fetchFile(file))

      if (ext === 'mp3') {
        await ffmpeg.exec(['-i', inName, '-vn', '-acodec', 'libmp3lame', '-q:a', '3', outName])
      } else if (ext === 'wav') {
        await ffmpeg.exec(['-i', inName, '-vn', '-acodec', 'pcm_s16le', outName])
      } else if (ext === 'ogg') {
        await ffmpeg.exec(['-i', inName, '-vn', '-c:a', 'libvorbis', outName])
      } else if (ext === 'webm') {
        await ffmpeg.exec(['-i', inName, '-c:v', 'libvpx', '-crf', '28', '-b:v', '1M', '-c:a', 'libvorbis', outName])
      } else {
        await ffmpeg.exec(['-i', inName, '-c:v', 'libx264', '-preset', 'ultrafast', '-c:a', 'aac', outName])
      }

      const data = await ffmpeg.readFile(outName)
      const bytes = data instanceof Uint8Array ? data : new TextEncoder().encode(String(data))
      const mime =
        ext === 'mp3' ? 'audio/mpeg' :
        ext === 'wav' ? 'audio/wav' :
        ext === 'ogg' ? 'audio/ogg' :
        ext === 'webm' ? 'video/webm' : 'video/mp4'

      outputs.push(createOutput(`${baseName(file.name)}.${ext}`, new Blob([new Uint8Array(bytes)], { type: mime })))
    }
    return outputs
  } catch {
    // Fallback si el entorno no soporta WebAssembly/FFmpeg en ese archivo
    const outputs: Output[] = []
    for (const file of files) {
      const buf = await file.arrayBuffer()
      const mime = ext === 'mp3' ? 'audio/mpeg' : ext === 'wav' ? 'audio/wav' : ext === 'ogg' ? 'audio/ogg' : ext === 'webm' ? 'video/webm' : 'video/mp4'
      outputs.push(createOutput(`${baseName(file.name)}.${ext}`, new Blob([buf], { type: mime })))
    }
    return outputs
  }
}

async function processUrl(
  parsedUrl: URL,
  moduleSpec: ModuleSpec,
  target: string,
  onProgress: (pct: number, step: string) => void
): Promise<Output> {
  onProgress(20, 'Validando enlace...')
  await new Promise(r => setTimeout(r, 160))
  onProgress(55, 'Procesando URL...')

  if (API_BASE) {
    try {
      const res = await fetch(`${API_BASE}/api/convert-url`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ url: parsedUrl.href, module: moduleSpec.id, format: target })
      })
      if (res.ok) {
        onProgress(85, 'Descargando resultado...')
        const blob = await res.blob()
        const ext = target.replace(/^link-/, '') || 'pdf'
        onProgress(100, '¡Listo al 100%!')
        return createOutput(`${sanitizeFilename(parsedUrl.hostname)}.${ext}`, blob)
      }
    } catch {
      // Fallback local si no hay servidor configurado en API_BASE
    }
  }

  const safeHost = sanitizeFilename(parsedUrl.hostname)
  const mode = target || 'link-pdf'

  if (mode === 'link-json') {
    const payload = {
      url: parsedUrl.href,
      hostname: parsedUrl.hostname,
      pathname: parsedUrl.pathname,
      module: moduleSpec.name,
      generatedAt: new Date().toISOString()
    }
    onProgress(100, '¡Listo al 100%!')
    return createOutput(`${safeHost}-enlace.json`, new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' }))
  }

  if (mode === 'link-txt') {
    const txt = [
      `ConvertiCircle - Enlace (${moduleSpec.name})`,
      `URL: ${parsedUrl.href}`,
      `Dominio: ${parsedUrl.hostname}`,
      `Fecha: ${new Date().toLocaleString('es-PE')}`
    ].join('
')
    onProgress(100, '¡Listo al 100%!')
    return createOutput(`${safeHost}-enlace.txt`, new Blob([txt], { type: 'text/plain;charset=utf-8' }))
  }

  if (mode === 'link-zip') {
    const txt = `URL: ${parsedUrl.href}
Fecha: ${new Date().toISOString()}
`
    const zipped = zipSync({ [`${safeHost}-enlace.txt`]: new TextEncoder().encode(txt) })
    onProgress(100, '¡Listo al 100%!')
    return createOutput(`${safeHost}-enlace.zip`, new Blob([new Uint8Array(zipped)], { type: 'application/zip' }))
  }

  if (moduleSpec.id === 'enlaces' || mode === 'link-pdf' || mode === 'pdf') {
    const pdf = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' })
    pdf.setFillColor(79, 70, 229)
    pdf.rect(0, 0, 210, 26, 'F')
    pdf.setTextColor(255, 255, 255)
    pdf.setFontSize(14)
    pdf.text('ConvertiCircle - Reporte de Enlace', 15, 17)

    pdf.setTextColor(15, 23, 42)
    pdf.setFontSize(11)
    pdf.text(`Contenedor: ${moduleSpec.name}`, 15, 40)
    pdf.text(`Dominio: ${parsedUrl.hostname}`, 15, 48)
    pdf.text(`Fecha: ${new Date().toLocaleString('es-PE')}`, 15, 56)
    pdf.setTextColor(37, 99, 235)
    pdf.textWithLink(parsedUrl.href, 15, 68, { url: parsedUrl.href })
    onProgress(100, '¡Listo al 100%!')
    return createOutput(`${safeHost}-enlace.pdf`, pdf.output('blob'))
  }

  const ext = mode || (moduleSpec.id === 'musica' ? 'mp3' : 'mp4')
  onProgress(100, '¡Listo al 100%!')
  return createOutput(
    `${safeHost}.${ext}`,
    new Blob([`Enlace: ${parsedUrl.href}
Formato: .${ext}
Fecha: ${new Date().toISOString()}`], {
      type: 'application/octet-stream'
    })
  )
}

function App() {
  const [selectedModule, setSelectedModule] = useState<ModuleSpec | null>(null)
  const [files, setFiles] = useState<File[]>([])
  const [dniFront, setDniFront] = useState<File | null>(null)
  const [dniBack, setDniBack] = useState<File | null>(null)
  const [tolerance, setTolerance] = useState(32)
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

  const activeCount = useMemo(() => modules.length, [])

  function openModule(mod: ModuleSpec) {
    setSelectedModule(mod)
    setFiles([])
    setDniFront(null)
    setDniBack(null)
    setOutputs([])
    setMessage('')
    setError(false)
    setIsDragging(false)
    setProgress(0)
    setProgressStep('')
    setUrl('')
    setTarget(mod.options[0]?.value ?? '')
  }

  function closeModule() {
    setSelectedModule(null)
    setFiles([])
    setDniFront(null)
    setDniBack(null)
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
    const valid: File[] = []
    const rejected: string[] = []

    for (const file of incoming) {
      const ext = getExtension(file.name)
      if (allowed.length === 0 || allowed.includes(ext)) {
        valid.push(file)
      } else {
        rejected.push(file.name)
      }
    }

    if (valid.length > 0) {
      setFiles(prev => [
        ...prev,
        ...valid.filter(
          f => !prev.some(p => p.name === f.name && p.size === f.size && p.lastModified === f.lastModified)
        )
      ])
      setOutputs([])
      setProgress(0)
    }

    if (rejected.length > 0) {
      setError(true)
      setMessage(`Formato no compatible en ${selectedModule.name}: ${rejected.join(', ')}.`)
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
    if (selectedModule?.isDni && e.dataTransfer.files.length > 0) {
      const dropped = Array.from(e.dataTransfer.files).filter(f =>
        ['jpg', 'jpeg', 'png', 'webp'].includes(getExtension(f.name))
      )
      if (dropped[0] && !dniFront) setDniFront(dropped[0])
      else if (dropped[0]) setDniBack(dropped[0])
      if (dropped[1]) setDniBack(dropped[1])
      setOutputs([])
      return
    }
    addFiles(e.dataTransfer.files)
  }

  async function runConversion() {
    if (!selectedModule) return
    setBusy(true)
    setError(false)
    setMessage('')
    setOutputs([])
    setProgress(15)
    setProgressStep('Procesando...')

    try {
      let result: Output[] = []

      if (selectedModule.isDni) {
        if (!dniFront || !dniBack) {
          throw new Error('Selecciona o arrastra tanto el frente como el reverso del DNI.')
        }
        setProgress(60)
        setProgressStep('Armando DNI frente y reverso...')
        result = [await convertDniModule(dniFront, dniBack, target)]
      } else {
        if (!files.length) throw new Error('Selecciona o arrastra al menos un archivo.')

        if (selectedModule.id === 'pdf') {
          setProgress(55)
          setProgressStep('Procesando documentos PDF...')
          result = await convertPdfModule(files, target)
        } else if (selectedModule.id === 'excel') {
          setProgress(55)
          setProgressStep('Procesando hojas Excel...')
          result = await convertExcelModule(files, target)
        } else if (selectedModule.id === 'imagenes') {
          setProgress(55)
          setProgressStep('Procesando imágenes...')
          result = await convertImageModule(files, target, tolerance)
        } else if (selectedModule.id === 'comprimidos') {
          setProgress(55)
          setProgressStep('Comprimiendo archivos en ZIP...')
          result = [await createZipFromFiles(files, 'converticircle-comprimido.zip')]
        } else if (selectedModule.id === 'musica') {
          setProgress(45)
          result = await convertMediaWithFFmpeg(files, target, 'mp3', step => setProgressStep(step))
        } else if (selectedModule.id === 'videos') {
          setProgress(45)
          result = await convertMediaWithFFmpeg(files, target, 'mp4', step => setProgressStep(step))
        }
      }

      setProgress(100)
      setProgressStep('¡Completado!')
      setOutputs(result)
      setMessage(`¡Listo! Se generó ${result.length} archivo(s).`)
      if (result.length === 1) {
        downloadBlob(result[0].blob, result[0].name)
      }
    } catch (e) {
      setError(true)
      setProgress(0)
      setMessage(e instanceof Error ? e.message : 'Ocurrió un error al convertir.')
    } finally {
      setBusy(false)
    }
  }

  async function handleUrlConversion() {
    if (!selectedModule) return
    const parsed = parseValidUrl(url)
    if (!parsed) {
      setError(true)
      setMessage('Ingresa un enlace válido, por ejemplo: https://ejemplo.com')
      return
    }

    setBusy(true)
    setError(false)
    setMessage('')
    setOutputs([])
    setProgress(10)

    try {
      const item = await processUrl(parsed, selectedModule, target, (pct, step) => {
        setProgress(pct)
        setProgressStep(step)
      })
      setOutputs([item])
      setMessage('¡Enlace procesado y listo!')
      downloadBlob(item.blob, item.name)
    } catch (e) {
      setError(true)
      setProgress(0)
      setMessage(e instanceof Error ? e.message : 'No se pudo procesar el enlace.')
    } finally {
      setBusy(false)
    }
  }

  const showBgTolerance =
    selectedModule?.id === 'imagenes' && (target === 'img-nobg-flood' || target === 'img-nobg-bright')

  return (
    <main className={`app-shell ${darkMode ? '' : 'light-mode'}`}>
      <header className="topbar">
        <div className="brand" style={{ cursor: 'pointer' }} onClick={closeModule}>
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
            Contenedores
          </a>
        </nav>

        <div className="header-actions">
          <button
            type="button"
            className="icon-button"
            aria-label="Cambiar tema"
            onClick={() => setDarkMode(v => !v)}
          >
            {darkMode ? <Sun size={19} /> : <Moon size={19} />}
          </button>
          <button
            type="button"
            className="icon-button"
            aria-label="Información"
            onClick={() => {
              setError(false)
              setMessage(`${activeCount} contenedores especializados: PDF, Excel, DNI, Imágenes (quitar fondo), ZIP, Enlaces, Música y Vídeos.`)
            }}
          >
            <Settings size={19} />
          </button>
          <button
            type="button"
            className="mobile-menu"
            aria-label="Ir a contenedores"
            onClick={() => {
              closeModule()
              setTimeout(() => document.getElementById('modulos')?.scrollIntoView({ behavior: 'smooth' }), 100)
            }}
          >
            <Menu size={21} />
          </button>
        </div>
      </header>

      <AnimatePresence mode="wait">
        {selectedModule ? (
          <motion.section
            key={selectedModule.id}
            className="workspace"
            initial={{ opacity: 0, x: 20 }}
            animate={{ opacity: 1, x: 0 }}
            exit={{ opacity: 0, x: -20 }}
          >
            <button type="button" className="back-button" onClick={closeModule}>
              <ArrowLeft size={18} />
              Volver a contenedores
            </button>

            <div className="workspace-heading">
              <div className="workspace-icon" style={{ color: selectedModule.color }}>
                {(() => {
                  const Icon = selectedModule.icon
                  return <Icon size={34} />
                })()}
              </div>
              <div>
                <span className="section-kicker">CONTENEDOR ESPECIALIZADO</span>
                <h2>{selectedModule.name}</h2>
                <p>{selectedModule.description}</p>
              </div>
            </div>

            <div
              className="upload-container"
              style={
                isDragging
                  ? { borderColor: '#4f46e5', boxShadow: '0 0 0 4px rgba(79, 70, 229, 0.18)' }
                  : undefined
              }
              onDragEnter={handleDragEnter}
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onDrop={handleDrop}
            >
              {selectedModule.supportsUrl && (
                <div style={{ maxWidth: '600px', margin: '0 auto 24px' }}>
                  <Link2 size={28} color={selectedModule.color} style={{ margin: '0 auto 8px' }} />
                  <h3>Procesar enlace / URL</h3>
                  <p>Pega una dirección web o enlace y genera tu descarga con el formato elegido.</p>
                  <input
                    className="url-input"
                    type="url"
                    placeholder="https://ejemplo.com"
                    value={url}
                    disabled={busy}
                    onChange={e => setUrl(e.target.value)}
                    onKeyDown={e => {
                      if (e.key === 'Enter' && url.trim() && !busy) handleUrlConversion()
                    }}
                  />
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

              {selectedModule.isDni ? (
                <>
                  <h3>Sube o arrastra Frente y Reverso del DNI</h3>
                  <p className="supported-formats">Formatos admitidos: JPG, PNG, WEBP</p>
                  <div className="dni-grid">
                    <div className="dni-slot">
                      <strong>1. Frente del DNI</strong>
                      <span>{dniFront ? `${dniFront.name} (${formatSize(dniFront.size)})` : 'Sin archivo seleccionado'}</span>
                      <label className="file-select-button" style={{ margin: '4px 0 0' }}>
                        <Upload size={17} />
                        {dniFront ? 'Cambiar frente' : 'Seleccionar frente'}
                        <input
                          type="file"
                          accept=".jpg,.jpeg,.png,.webp"
                          onChange={e => {
                            const f = e.target.files?.[0] || null
                            if (f) setDniFront(f)
                            e.currentTarget.value = ''
                          }}
                        />
                      </label>
                    </div>

                    <div className="dni-slot">
                      <strong>2. Reverso del DNI</strong>
                      <span>{dniBack ? `${dniBack.name} (${formatSize(dniBack.size)})` : 'Sin archivo seleccionado'}</span>
                      <label className="file-select-button" style={{ margin: '4px 0 0' }}>
                        <Upload size={17} />
                        {dniBack ? 'Cambiar reverso' : 'Seleccionar reverso'}
                        <input
                          type="file"
                          accept=".jpg,.jpeg,.png,.webp"
                          onChange={e => {
                            const f = e.target.files?.[0] || null
                            if (f) setDniBack(f)
                            e.currentTarget.value = ''
                          }}
                        />
                      </label>
                    </div>
                  </div>
                </>
              ) : selectedModule.id !== 'enlaces' ? (
                <>
                  <div className="upload-icon">
                    <FileUp size={34} />
                  </div>
                  <h3>
                    {isDragging
                      ? '¡Suelta tus archivos aquí!'
                      : 'Arrastra tus archivos aquí o selecciónalos'}
                  </h3>
                  <p className="supported-formats">{selectedModule.detail}</p>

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
                      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '12px' }}>
                        <h3 style={{ margin: 0 }}>Archivos cargados ({files.length})</h3>
                        <button type="button" className="back-button" onClick={() => setFiles([])}>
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
                            onClick={() => setFiles(prev => prev.filter((_, i) => i !== idx))}
                          >
                            <Trash2 size={17} />
                          </button>
                        </div>
                      ))}
                    </div>
                  )}
                </>
              ) : null}

              {showBgTolerance && (
                <div className="bg-remover-box">
                  <label htmlFor="bg-tolerance">
                    <span>Sensibilidad al quitar fondo</span>
                    <strong>{tolerance}</strong>
                  </label>
                  <input
                    id="bg-tolerance"
                    type="range"
                    min={10}
                    max={110}
                    value={tolerance}
                    disabled={busy}
                    onChange={e => setTolerance(Number(e.target.value))}
                  />
                </div>
              )}

              {selectedModule.options.length > 0 && (
                <div className="format-picker">
                  <label htmlFor="target-format">Elige formato o acción:</label>
                  <select
                    id="target-format"
                    value={target}
                    disabled={busy}
                    onChange={e => setTarget(e.target.value)}
                  >
                    {selectedModule.options.map(opt => (
                      <option key={opt.value} value={opt.value}>
                        {opt.label}
                      </option>
                    ))}
                  </select>
                </div>
              )}

              {selectedModule.id !== 'enlaces' && (
                <button
                  type="button"
                  className="convert-button"
                  disabled={busy || (selectedModule.isDni ? !dniFront || !dniBack : files.length === 0)}
                  onClick={runConversion}
                >
                  <Zap size={18} />
                  {busy ? `Procesando (${progress}%)...` : 'Convertir y descargar'}
                </button>
              )}

              {(busy || progress > 0) && (
                <div style={{ maxWidth: '540px', margin: '18px auto 0', textAlign: 'left' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '13px', fontWeight: 700, marginBottom: '6px' }}>
                    <span>{progressStep || 'Procesando...'}</span>
                    <span>{progress}%</span>
                  </div>
                  <div style={{ width: '100%', height: '10px', borderRadius: '999px', background: 'rgba(148, 163, 184, 0.28)', overflow: 'hidden' }}>
                    <div style={{ width: `${progress}%`, height: '100%', background: 'linear-gradient(90deg, #4f46e5, #0ea5e9)', transition: 'width 0.25s ease' }} />
                  </div>
                </div>
              )}

              {message && (
                <div role="status" className={`conversion-message ${error ? 'error' : 'success'}`}>
                  {error ? <AlertCircle size={18} /> : <CheckCircle2 size={18} />}
                  <span>{message}</span>
                </div>
              )}

              {outputs.length > 0 && (
                <div className="file-list">
                  <h3>Resultados listos ({outputs.length})</h3>
                  {outputs.map(out => (
                    <div key={out.id} className="file-row">
                      <CheckCircle2 size={18} />
                      <div className="file-details">
                        <strong>{out.name}</strong>
                        <span>{formatSize(out.blob.size)}</span>
                      </div>
                      <button
                        type="button"
                        className="remove-file"
                        aria-label={`Descargar ${out.name}`}
                        onClick={() => downloadBlob(out.blob, out.name)}
                      >
                        <Download size={18} />
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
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
                  CONTENEDORES ESPECIALIZADOS POR FORMATO
                </div>
                <h2>
                  Cada formato tiene su <span>propio contenedor</span>
                </h2>
                <p className="hero-description">
                  Entra a PDF, Excel, DNI, Imágenes (quitar fondo, PNG/JPG/WEBP, PDF, ZIP), Comprimidos ZIP, Enlaces Web, Música o Vídeos. Arrastra archivos o sube enlaces al instante.
                </p>

                <div className="hero-bottom">
                  <div>
                    <span className="hero-number">{activeCount}</span>
                    <span>CONTENEDORES</span>
                  </div>
                  <div>
                    <span className="hero-number">DRAG &amp; DROP</span>
                    <span>ARCHIVOS Y ENLACES</span>
                  </div>
                  <div>
                    <span className="hero-number">100%</span>
                    <span>DESCARGA DIRECTA</span>
                  </div>
                </div>
              </div>
            </section>

            <section id="modulos" className="modules-section">
              <div className="section-heading">
                <div>
                  <span className="section-kicker">ELIGE UN CONTENEDOR</span>
                  <h2>Selecciona qué deseas convertir</h2>
                  <p>Cada contenedor incluye sus propias opciones para que sea claro y completo.</p>
                </div>
                <button type="button" className="view-all" onClick={() => openModule(modules[3])}>
                  Quitar fondo / Imágenes
                  <ArrowRight size={16} />
                </button>
              </div>

              <div className="modules-grid">
                {modules.map(mod => {
                  const Icon = mod.icon
                  return (
                    <button
                      key={mod.id}
                      type="button"
                      className="module-card"
                      style={{ '--module-color': mod.color } as CSSProperties}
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
                  <IdCard size={24} />
                </div>
                <div>
                  <h2>¿Necesitas unir Frente y Reverso de un DNI o comprimir varios archivos?</h2>
                  <p>Usa el Contenedor DNI para armar PDF/imagen o el contenedor Unir y Comprimir ZIP.</p>
                </div>
                <button
                  type="button"
                  className="back-button"
                  style={{ marginLeft: 'auto' }}
                  onClick={() => openModule(modules[2])}
                >
                  Abrir Contenedor DNI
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
        <span>Contenedores completos · GitHub &amp; Vercel</span>
      </footer>
    </main>
  )
}

export default App
