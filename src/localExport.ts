import commonHanChars from './fontCommonHan.json'
import html2canvas from 'html2canvas'
import { jsPDF } from 'jspdf'
import { buildPdfFileName, buildPrintDocument } from './printDocument'
import type { PiPrintPayload } from './types'

const EXPORT_FRAME_WIDTH_PX = 1200
const EXPORT_FRAME_LOAD_TIMEOUT_MS = 6000
const EXPORT_ASSET_WAIT_TIMEOUT_MS = 8000
const EXPORT_IMAGE_FETCH_TIMEOUT_MS = 10_000
const EXPORT_IMAGE_MAX_BYTES = 15 * 1024 * 1024
const EXPORT_IMAGES_MAX_TOTAL_BYTES = 40 * 1024 * 1024
const EXPORT_IMAGE_MAX_COUNT = 100
const EXPORT_IMAGE_MAX_DIMENSION_PX = 12_000
const EXPORT_IMAGE_MAX_PIXELS = 40_000_000
const EXPORT_IMAGES_MAX_TOTAL_PIXELS = 80_000_000
const PDF_RENDER_SCALE = 2
const PDF_MAX_PAGE_LENGTH_MM = 5080
const LONG_IMAGE_MAX_DIMENSION_PX = 30_000
const LONG_IMAGE_MAX_PIXELS = 20_000_000
const PDF_MIN_RENDER_SCALE = 1.25
const LONG_IMAGE_MIN_SCALE = 1.25
const LONG_IMAGE_PREFERRED_SCALE = 2
const LONG_IMAGE_PAGE_GAP_PX = 16

// ---- 可编辑（矢量文字）PDF 导出：不需要弹出窗口，直接在页面内生成并下载 ----
// 按页面实际排版位置，逐个画出背景、边框线、图片和真实文字（可选中、可复制）。
// 中文字体使用开源的思源黑体 Noto Sans SC（SIL Open Font License，见 public/fonts/OFL.txt），只嵌入用到的字。
// 排版和 PDF 用同一个字体文件，Windows / Mac 导出的换行位置一致。
// 平时用「常用字版」字体（约 2.8MB，含 GB2312 常用汉字 6763 个和全部英文、俄文、符号），
// 只有单据里出现常用字以外的生僻字时，才改用完整字体（约 10MB）。国内网络访问 GitHub 慢，这样首次导出快很多。
const VECTOR_FONT_FULL_URL = './fonts/NotoSansSC.ttf'
const VECTOR_FONT_COMMON_URL = './fonts/NotoSansSC-common.ttf'
const VECTOR_FONT_VFS_NAME = 'NotoSansSC.ttf'
const VECTOR_FONT_CSS_FAMILY = 'PrintDesk Noto Sans SC'
const VECTOR_FONT_PDF_NAME = 'NotoSansSC'
const PX_TO_PT = 0.75
const COMMON_HAN = new Set(Array.from(commonHanChars as string))
const HAN_RE = /[\u3400-\u9fff\uf900-\ufaff]|[\ud840-\ud8bf][\udc00-\udfff]/gu

function toAbsoluteUrl(url: string): string {
  return typeof window === 'undefined' ? url : new URL(url, window.location.href).href
}

function buildVectorExportStyles(fontUrl: string): string {
  return `
  @font-face { font-family: "${VECTOR_FONT_CSS_FAMILY}"; src: url("${toAbsoluteUrl(fontUrl)}") format("truetype"); font-weight: 100 900; }
  *, *::before, *::after { font-family: "${VECTOR_FONT_CSS_FAMILY}", Arial, sans-serif !important; }
  *, *::before, *::after { letter-spacing: normal !important; }
  /* 预览时为适应窗口会把飞书模板页面缩小（zoom），导出时按原始尺寸排版，保证线条和文字比例正确。 */
  .official-page { zoom: 1 !important; }
`
}

export const VECTOR_EXPORT_STYLES = buildVectorExportStyles(VECTOR_FONT_COMMON_URL)

/** 单据里有没有常用字版字体里没有的生僻字。 */
function needsFullFont(text: string): boolean {
  for (const match of text.matchAll(HAN_RE)) {
    if (!COMMON_HAN.has(match[0])) return true
  }
  return false
}

/** 准备导出用的页面：先用常用字版字体排版，发现生僻字再换完整字体重新排版。 */
export async function prepareVectorExportFrame(
  payload: PiPrintPayload,
): Promise<{ frame: PreparedExportFrame; fontUrl: string }> {
  const frame = await prepareExportFrame(payload, buildVectorExportStyles(getFontCssUrl(VECTOR_FONT_COMMON_URL)))
  if (!needsFullFont(frame.document.body?.innerText ?? '')) {
    return { frame, fontUrl: VECTOR_FONT_COMMON_URL }
  }
  frame.dispose()
  const fullFrame = await prepareExportFrame(payload, buildVectorExportStyles(getFontCssUrl(VECTOR_FONT_FULL_URL)))
  return { frame: fullFrame, fontUrl: VECTOR_FONT_FULL_URL }
}

// ---- 导出用字体的下载 ----
// 2026-12-03：同事电脑访问 GitHub 很慢，字体（约 2.8MB）下载会卡住不动，
// 以前没有超时，PDF 就一直显示“导出中”（Word 不需要字体文件，所以正常）。
// 现在：先从插件自己的地址下载，8 秒还没下完就同时从国内能访问的镜像（jsDelivr）下载，谁先下完用谁；
// 30 秒内一个字节都没收到、或总共超过 90 秒，就放弃，改用“图片版 PDF”导出，保证一定能导出。
const FONT_MIRROR_BASES = [
  'https://fastly.jsdelivr.net/gh/EASON2795/feishu-print-desk@main/public/',
  'https://cdn.jsdelivr.net/gh/EASON2795/feishu-print-desk@main/public/',
  'https://gcore.jsdelivr.net/gh/EASON2795/feishu-print-desk@main/public/',
]
const FONT_MIRROR_DELAY_MS = 8_000
const FONT_STALL_TIMEOUT_MS = 30_000
const FONT_TOTAL_TIMEOUT_MS = 90_000

type LoadedFont = { base64: string; blobUrl: string }
const vectorFontPromises = new Map<string, Promise<LoadedFont>>()
const loadedFonts = new Map<string, LoadedFont>()

/** 排版用的字体地址：已经下载好的用本机副本（不用再下载，也保证排版和 PDF 用同一个字体）。 */
function getFontCssUrl(fontUrl: string): string {
  return loadedFonts.get(fontUrl)?.blobUrl ?? toAbsoluteUrl(fontUrl)
}

function fontSourceUrls(fontUrl: string): string[] {
  const relative = fontUrl.replace(/^\.\//, '')
  return [toAbsoluteUrl(fontUrl), ...FONT_MIRROR_BASES.map((base) => base + relative)]
}

async function downloadFontBytes(url: string, signal: AbortSignal): Promise<Uint8Array> {
  const stall = new AbortController()
  const onAbort = () => stall.abort()
  signal.addEventListener('abort', onAbort, { once: true })
  let stallTimer = window.setTimeout(() => stall.abort(), FONT_STALL_TIMEOUT_MS)
  const resetStall = () => {
    window.clearTimeout(stallTimer)
    stallTimer = window.setTimeout(() => stall.abort(), FONT_STALL_TIMEOUT_MS)
  }
  try {
    const response = await fetch(url, { mode: 'cors', credentials: 'omit', signal: stall.signal })
    if (!response.ok || !response.body) throw new Error(`HTTP ${response.status}`)
    const reader = response.body.getReader()
    const chunks: Uint8Array[] = []
    let size = 0
    while (true) {
      const result = await reader.read()
      if (result.done) break
      chunks.push(result.value)
      size += result.value.byteLength
      resetStall()
    }
    const bytes = new Uint8Array(size)
    let offset = 0
    for (const chunk of chunks) {
      bytes.set(chunk, offset)
      offset += chunk.byteLength
    }
    // TrueType 字体开头是 00 01 00 00；防止镜像返回错误页面被当成字体。
    if (size < 1000 || bytes[0] !== 0 || bytes[1] !== 1) throw new Error('not a font')
    return bytes
  } finally {
    window.clearTimeout(stallTimer)
    signal.removeEventListener('abort', onAbort)
  }
}

function fetchFontFromAnySource(fontUrl: string): Promise<Uint8Array> {
  const sources = fontSourceUrls(fontUrl)
  const controller = new AbortController()
  return new Promise<Uint8Array>((resolve, reject) => {
    let settled = false
    let pending = 0
    let mirrorsStarted = false
    const timers: number[] = []
    const finish = (error: Error | null, bytes?: Uint8Array) => {
      if (settled) return
      settled = true
      timers.forEach((timer) => window.clearTimeout(timer))
      controller.abort()
      if (bytes) resolve(bytes)
      else reject(error)
    }
    const start = (url: string) => {
      pending += 1
      downloadFontBytes(url, controller.signal).then(
        (bytes) => finish(null, bytes),
        () => {
          pending -= 1
          if (!mirrorsStarted) startMirrors()
          else if (pending === 0) finish(new Error('导出用的字体文件下载失败。'))
        },
      )
    }
    const startMirrors = () => {
      if (mirrorsStarted || settled) return
      mirrorsStarted = true
      sources.slice(1).forEach(start)
    }
    start(sources[0])
    timers.push(window.setTimeout(startMirrors, FONT_MIRROR_DELAY_MS))
    timers.push(window.setTimeout(() => finish(new Error('导出用的字体文件下载超时。')), FONT_TOTAL_TIMEOUT_MS))
  })
}

export function loadVectorFont(fontUrl: string): Promise<LoadedFont> {
  let promise = vectorFontPromises.get(fontUrl)
  if (!promise) {
    promise = (async () => {
      const bytes = await fetchFontFromAnySource(fontUrl)
      let binary = ''
      const chunkSize = 0x8000
      for (let offset = 0; offset < bytes.length; offset += chunkSize) {
        binary += String.fromCharCode(...bytes.subarray(offset, offset + chunkSize))
      }
      const loaded = {
        base64: window.btoa(binary),
        blobUrl: URL.createObjectURL(new Blob([bytes.buffer as ArrayBuffer], { type: 'font/ttf' })),
      }
      loadedFonts.set(fontUrl, loaded)
      return loaded
    })().catch((error) => {
      vectorFontPromises.delete(fontUrl)
      throw error
    })
    vectorFontPromises.set(fontUrl, promise)
  }
  return promise
}

/** 插件打开后在后台先把常用字版字体下载好，点导出时就不用再等。失败也不影响使用。 */
export function preloadExportFont(): void {
  void loadVectorFont(VECTOR_FONT_COMMON_URL).catch(() => undefined)
}

export async function buildVectorPdfBlob(payload: PiPrintPayload): Promise<Blob> {
  // 先把字体下载好再排版，排版和 PDF 用同一份字体，文字位置才对得上。
  await loadVectorFont(VECTOR_FONT_COMMON_URL)
  let { frame, fontUrl } = await prepareVectorExportFrame(payload)
  if (fontUrl !== VECTOR_FONT_COMMON_URL && !loadedFonts.has(fontUrl)) {
    frame.dispose()
    await loadVectorFont(fontUrl)
    ;({ frame, fontUrl } = await prepareVectorExportFrame(payload))
  }
  const fontBase64 = (await loadVectorFont(fontUrl)).base64

  try {
    const pages = getExportPages(frame.document)
    let pdf: InstanceType<typeof jsPDF> | null = null

    for (const [index, page] of pages.entries()) {
      const pageRect = page.getBoundingClientRect()
      const widthPt = Math.max(1, pageRect.width * PX_TO_PT)
      const heightPt = Math.max(1, pageRect.height * PX_TO_PT)
      const orientation = widthPt > heightPt ? 'landscape' : 'portrait'

      if (!pdf) {
        pdf = new jsPDF({ compress: true, format: [widthPt, heightPt], orientation, unit: 'pt' })
        pdf.addFileToVFS(VECTOR_FONT_VFS_NAME, fontBase64)
        pdf.addFont(VECTOR_FONT_VFS_NAME, VECTOR_FONT_PDF_NAME, 'normal')
      } else {
        pdf.addPage([widthPt, heightPt], orientation)
      }

      drawPageAsVector(pdf, page, pageRect)

      if (index % 2 === 1) {
        await yieldToBrowser()
      }
    }

    if (!pdf) {
      throw new Error('没有找到可以导出的单据页面。')
    }

    return pdf.output('blob')
  } finally {
    frame.dispose()
  }
}

type VectorPdf = InstanceType<typeof jsPDF>
type Rgba = { r: number; g: number; b: number; a: number }

function drawPageAsVector(pdf: VectorPdf, page: HTMLElement, pageRect: DOMRect) {
  const view = page.ownerDocument.defaultView
  if (!view) {
    return
  }
  const toX = (px: number) => (px - pageRect.left) * PX_TO_PT
  const toY = (px: number) => (px - pageRect.top) * PX_TO_PT
  const elements = [page, ...Array.from(page.querySelectorAll<Element>('*'))].filter((element) =>
    isElementVisible(element, view),
  )

  // 1. 背景色
  for (const element of elements) {
    if (isSvgNode(element) && element.localName !== 'svg') continue
    const style = view.getComputedStyle(element)
    const color = parseCssColor(style.backgroundColor)
    if (!color || color.a < 0.05 || (element === page && isWhite(color))) continue
    for (const rect of Array.from(element.getClientRects())) {
      if (rect.width <= 0 || rect.height <= 0) continue
      pdf.setFillColor(color.r, color.g, color.b)
      pdf.rect(toX(rect.left), toY(rect.top), rect.width * PX_TO_PT, rect.height * PX_TO_PT, 'F')
    }
  }

  // 2. 图片
  for (const element of elements) {
    if (element.localName !== 'img') continue
    const image = element as HTMLImageElement
    const rect = image.getBoundingClientRect()
    if (rect.width <= 0 || rect.height <= 0 || !image.naturalWidth) continue
    const box = fitImageBox(image, rect, view)
    const dataUrl = imageToJpegDataUrl(image, box.width, box.height)
    if (dataUrl) {
      try {
        pdf.addImage(dataUrl, 'JPEG', toX(box.left), toY(box.top), box.width * PX_TO_PT, box.height * PX_TO_PT, undefined, 'FAST')
      } catch {
        // 单张图片无法写入时跳过，不影响其余文字和表格导出。
      }
    }
  }

  // 3. 边框线
  for (const element of elements) {
    if (isSvgNode(element)) continue
    const style = view.getComputedStyle(element)
    const rect = element.getBoundingClientRect()
    if (rect.width <= 0 && rect.height <= 0) continue
    const scale = getElementScale(element)
    const sides = [
      ['Top', rect.left, rect.top, rect.right, rect.top, 1],
      ['Bottom', rect.left, rect.bottom, rect.right, rect.bottom, -1],
      ['Left', rect.left, rect.top, rect.left, rect.bottom, 1],
      ['Right', rect.right, rect.top, rect.right, rect.bottom, -1],
    ] as const
    for (const [side, x1, y1, x2, y2, inward] of sides) {
      const borderStyle = style.getPropertyValue(`border-${side.toLowerCase()}-style`)
      const widthPx = parseFloat(style.getPropertyValue(`border-${side.toLowerCase()}-width`)) * scale
      const color = parseCssColor(style.getPropertyValue(`border-${side.toLowerCase()}-color`))
      if (!widthPx || borderStyle === 'none' || borderStyle === 'hidden' || !color || color.a < 0.05) continue
      const offset = (widthPx / 2) * inward
      const horizontal = side === 'Top' || side === 'Bottom'
      pdf.setDrawColor(color.r, color.g, color.b)
      pdf.setLineWidth(widthPx * PX_TO_PT)
      pdf.setLineDashPattern(borderStyle === 'dashed' ? [widthPx * 3, widthPx * 2] : borderStyle === 'dotted' ? [widthPx, widthPx] : [], 0)
      pdf.line(
        toX(horizontal ? x1 : x1 + offset),
        toY(horizontal ? y1 + offset : y1),
        toX(horizontal ? x2 : x2 + offset),
        toY(horizontal ? y2 + offset : y2),
      )
    }
  }
  pdf.setLineDashPattern([], 0)

  // 4. 文字（真实文字，可选中、可复制）
  pdf.setFont(VECTOR_FONT_PDF_NAME, 'normal')
  const walker = page.ownerDocument.createTreeWalker(page, NodeFilter.SHOW_TEXT)
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const textNode = node as Text
    const parent = textNode.parentElement
    if (!parent || !textNode.data.trim() || !isElementVisible(parent, view)) continue
    if (parent.closest('style, script, title')) continue
    if (isSvgNode(parent)) {
      drawSvgText(pdf, parent, view, toX, toY)
      continue
    }
    drawTextNode(pdf, textNode, parent, view, toX, toY)
  }
}

function drawTextNode(
  pdf: VectorPdf,
  textNode: Text,
  parent: Element,
  view: Window,
  toX: (px: number) => number,
  toY: (px: number) => number,
) {
  const style = view.getComputedStyle(parent)
  const color = parseCssColor(style.color) ?? { r: 0, g: 0, b: 0, a: 1 }
  const fontSizePx = parseFloat(style.fontSize) * getElementScale(parent)
  const isBold = Number.parseInt(style.fontWeight, 10) >= 600 || style.fontWeight === 'bold'
  const range = textNode.ownerDocument.createRange()
  const data = textNode.data
  type Run = { text: string; left: number; right: number; top: number; bottom: number }
  const runs: Run[] = []
  let current: Run | null = null

  for (let offset = 0; offset < data.length; ) {
    const codePoint = data.codePointAt(offset) ?? 0
    const length = codePoint > 0xffff ? 2 : 1
    const char = data.slice(offset, offset + length)
    range.setStart(textNode, offset)
    range.setEnd(textNode, offset + length)
    offset += length
    const rects = Array.from(range.getClientRects()).filter((rect) => rect.width > 0 || rect.height > 0)
    // 制表符等控制字符不写进 PDF（字体里没有这些字形，会导致后面整行文字丢失），按位置另起一段。
    const code = char.charCodeAt(0)
    if (!rects.length || code < 0x20 || code === 0x7f) {
      current = null
      continue
    }
    const rect = rects[rects.length - 1]
    const sameLine = current && Math.abs(rect.top - current.top) < fontSizePx * 0.5
    const contiguous = current && Math.abs(rect.left - current.right) < fontSizePx * 0.35
    if (current && sameLine && contiguous) {
      current.text += char
      current.right = rect.right
      current.bottom = Math.max(current.bottom, rect.bottom)
    } else {
      current = { text: char, left: rect.left, right: rect.right, top: rect.top, bottom: rect.bottom }
      runs.push(current)
    }
  }

  pdf.setTextColor(color.r, color.g, color.b)
  pdf.setFontSize(fontSizePx * PX_TO_PT)
  for (const run of runs) {
    const text = run.text.replace(/\s+$/u, '')
    if (!text.trim()) continue
    const centerY = (run.top + run.bottom) / 2
    const options: Record<string, unknown> = { baseline: 'middle' }
    if (isBold) {
      pdf.setDrawColor(color.r, color.g, color.b)
      pdf.setLineWidth(fontSizePx * PX_TO_PT * 0.035)
      options.renderingMode = 'fillThenStroke'
    }
    pdf.text(text, toX(run.left), toY(centerY), options)
  }
}

function drawSvgText(
  pdf: VectorPdf,
  element: Element,
  view: Window,
  toX: (px: number) => number,
  toY: (px: number) => number,
) {
  const text = (element.textContent ?? '').trim()
  const rect = element.getBoundingClientRect()
  if (!text || rect.width <= 0 || rect.height <= 0) return
  const style = view.getComputedStyle(element)
  const color = parseCssColor(style.fill) ?? parseCssColor(style.color) ?? { r: 0, g: 0, b: 0, a: 1 }
  pdf.setFontSize(10)
  const widthAt10 = pdf.getTextWidth(text)
  const sizeByWidth = widthAt10 > 0 ? (rect.width * PX_TO_PT * 10) / widthAt10 : 10
  const fontSizePt = Math.min(sizeByWidth, rect.height * PX_TO_PT * 1.05)
  pdf.setTextColor(color.r, color.g, color.b)
  pdf.setFontSize(fontSizePt)
  pdf.text(text, toX(rect.left), toY((rect.top + rect.bottom) / 2), { baseline: 'middle' })
}

// 导出页面在独立的 iframe 里，那里的元素不是本页面的 HTMLImageElement/SVGElement 实例，
// 所以不能用 instanceof 判断类型（否则图片和照片会全部被跳过），改按标签名和命名空间判断。
function isSvgNode(element: Element): boolean {
  return element.namespaceURI === 'http://www.w3.org/2000/svg'
}

function isElementVisible(element: Element, view: Window): boolean {
  const style = view.getComputedStyle(element)
  return style.display !== 'none' && style.visibility !== 'hidden' && style.opacity !== '0'
}

function getElementScale(element: Element): number {
  const offsetWidth = (element as HTMLElement).offsetWidth
  if (typeof offsetWidth === 'number' && offsetWidth > 0) {
    const ratio = element.getBoundingClientRect().width / offsetWidth
    if (Number.isFinite(ratio) && ratio > 0) return ratio
  }
  return 1
}

export function fitImageBox(image: HTMLImageElement, rect: DOMRect, view: Window) {
  const fit = view.getComputedStyle(image).objectFit
  if (fit !== 'contain' && fit !== 'scale-down') {
    return { left: rect.left, top: rect.top, width: rect.width, height: rect.height }
  }
  const ratio = Math.min(rect.width / image.naturalWidth, rect.height / image.naturalHeight, fit === 'scale-down' ? 1 : Infinity)
  const width = image.naturalWidth * ratio
  const height = image.naturalHeight * ratio
  return { left: rect.left + (rect.width - width) / 2, top: rect.top + (rect.height - height) / 2, width, height }
}

// 照片按显示尺寸的 3 倍（约 200dpi）缩小后以 JPEG 写入，避免 PDF 体积过大。
function imageToJpegDataUrl(image: HTMLImageElement, displayWidth: number, displayHeight: number): string | null {
  try {
    const scale = Math.min(1, (displayWidth * 3) / image.naturalWidth, (displayHeight * 3) / image.naturalHeight)
    const canvas = document.createElement('canvas')
    canvas.width = Math.max(1, Math.round(image.naturalWidth * scale))
    canvas.height = Math.max(1, Math.round(image.naturalHeight * scale))
    const context = canvas.getContext('2d')
    if (!context) return null
    context.fillStyle = '#ffffff'
    context.fillRect(0, 0, canvas.width, canvas.height)
    context.drawImage(image, 0, 0, canvas.width, canvas.height)
    const url = canvas.toDataURL('image/jpeg', 0.88)
    releaseCanvas(canvas)
    return url
  } catch {
    return null
  }
}

export function parseCssColor(value: string | null | undefined): Rgba | null {
  if (!value) return null
  const match = value.match(/rgba?\(([^)]+)\)/)
  if (!match) return null
  const parts = match[1].split(/[\s,/]+/).filter(Boolean).map(Number)
  if (parts.length < 3 || parts.slice(0, 3).some((part) => !Number.isFinite(part))) return null
  return { r: parts[0], g: parts[1], b: parts[2], a: parts.length > 3 && Number.isFinite(parts[3]) ? parts[3] : 1 }
}

function isWhite(color: Rgba): boolean {
  return color.r > 250 && color.g > 250 && color.b > 250
}

/** 返回 'vector'（文字可选中）或 'image'（字体下载不了时改用的图片版 PDF）。 */
export async function exportVectorPdf(payload: PiPrintPayload): Promise<'vector' | 'image'> {
  let blob: Blob
  try {
    blob = await buildVectorPdfBlob(payload)
  } catch (error) {
    if (error instanceof Error && error.message.startsWith('导出用的字体文件')) {
      await exportPdf(payload)
      return 'image'
    }
    throw normalizeExportError(error, 'PDF 导出失败，请重试。')
  }
  downloadBlob(blob, buildPdfFileName(payload))
  return 'vector'
}

type PreparedExportFrame = {
  document: Document
  dispose: () => void
}

export async function exportPdf(payload: PiPrintPayload): Promise<void> {
  const frame = await prepareExportFrame(payload)

  try {
    const pages = getExportPages(frame.document)
    let pdf: InstanceType<typeof jsPDF> | null = null

    for (const [index, page] of pages.entries()) {
      const rect = page.getBoundingClientRect()
      const widthMm = pixelsToMillimeters(rect.width)
      const heightMm = pixelsToMillimeters(rect.height)
      if (Math.max(widthMm, heightMm) > PDF_MAX_PAGE_LENGTH_MM) {
        throw new Error('单个排版页面内容过长，无法导出 PDF。请调整模板分页后重试。')
      }
      const orientation = widthMm > heightMm ? 'landscape' : 'portrait'
      const renderScale = calculateSafeCanvasScale(
        rect.width,
        rect.height,
        PDF_RENDER_SCALE,
        PDF_MIN_RENDER_SCALE,
        '单个排版页面内容过长，无法清晰导出 PDF。请调整模板分页后重试。',
      )
      const canvas = await html2canvas(page, buildCanvasOptions(frame.document, renderScale))

      if (!pdf) {
        pdf = new jsPDF({
          compress: true,
          format: [widthMm, heightMm],
          orientation,
          unit: 'mm',
        })
      } else {
        pdf.addPage([widthMm, heightMm], orientation)
      }

      const pageWidth = pdf.internal.pageSize.getWidth()
      const pageHeight = pdf.internal.pageSize.getHeight()
      pdf.addImage(canvas.toDataURL('image/jpeg', 0.95), 'JPEG', 0, 0, pageWidth, pageHeight, undefined, 'FAST')
      releaseCanvas(canvas)

      if (index % 2 === 1) {
        await yieldToBrowser()
      }
    }

    if (!pdf) {
      throw new Error('没有找到可以导出的单据页面。')
    }

    downloadBlob(pdf.output('blob'), buildPdfFileName(payload))
  } catch (error) {
    throw normalizeExportError(error, 'PDF 导出失败，请重试。')
  } finally {
    frame.dispose()
  }
}

export async function exportLongImage(payload: PiPrintPayload): Promise<void> {
  const frame = await prepareExportFrame(payload)

  try {
    const pages = getExportPages(frame.document)
    const pageRects = pages.map((page) => page.getBoundingClientRect())
    const maxWidth = Math.max(...pageRects.map((rect) => rect.width))
    const totalHeight = pageRects.reduce((sum, rect) => sum + rect.height, 0)
    const totalGap = Math.max(0, pages.length - 1) * LONG_IMAGE_PAGE_GAP_PX
    const scale = calculateLongImageScale(maxWidth, totalHeight + totalGap)
    const canvasWidth = Math.ceil(maxWidth * scale)
    const canvasHeight = Math.ceil((totalHeight + totalGap) * scale)
    const longCanvas = document.createElement('canvas')
    longCanvas.width = canvasWidth
    longCanvas.height = canvasHeight
    const context = longCanvas.getContext('2d')
    if (!context) {
      throw new Error('浏览器无法创建长图画布，请改用“导出 PDF”。')
    }

    context.fillStyle = '#ffffff'
    context.fillRect(0, 0, canvasWidth, canvasHeight)
    let y = 0

    for (const page of pages) {
      const pageCanvas = await html2canvas(page, buildCanvasOptions(frame.document, scale))
      const x = Math.max(0, Math.round((canvasWidth - pageCanvas.width) / 2))
      context.drawImage(pageCanvas, x, y)
      y += pageCanvas.height + Math.round(LONG_IMAGE_PAGE_GAP_PX * scale)
      releaseCanvas(pageCanvas)
      await yieldToBrowser()
    }

    const blob = await canvasToBlob(longCanvas, 'image/png')
    releaseCanvas(longCanvas)
    downloadBlob(blob, buildLongImageFileName(payload))
  } catch (error) {
    throw normalizeExportError(error, '长图导出失败，请重试。')
  } finally {
    frame.dispose()
  }
}

export async function prepareExportFrame(payload: PiPrintPayload, extraStyles = ''): Promise<PreparedExportFrame> {
  const frame = document.createElement('iframe')
  frame.setAttribute('aria-hidden', 'true')
  frame.setAttribute('sandbox', 'allow-same-origin')
  frame.tabIndex = -1
  Object.assign(frame.style, {
    border: '0',
    height: '900px',
    left: '-100000px',
    pointerEvents: 'none',
    position: 'fixed',
    top: '0',
    width: `${EXPORT_FRAME_WIDTH_PX}px`,
  })

  const objectUrls: string[] = []
  const dispose = () => {
    frame.remove()
    objectUrls.forEach((url) => URL.revokeObjectURL(url))
  }

  try {
    const ready = waitForFrameLoad(frame)
    frame.srcdoc = buildExportDocument(payload, extraStyles)
    document.body.append(frame)
    await ready
    const frameDocument = frame.contentDocument
    if (!frameDocument) {
      throw new Error('导出页面初始化失败，请重试。')
    }

    await waitForDocumentAssets(frameDocument)
    await makeImagesCanvasReadable(frameDocument, objectUrls)
    return { document: frameDocument, dispose }
  } catch (error) {
    dispose()
    throw error
  }
}

function buildExportDocument(payload: PiPrintPayload, extraStyles = ''): string {
  const exportStyles = `
    body { background: #ffffff !important; }
    .invoice-stack, .official-stack { gap: 0 !important; padding: 0 !important; }
    .invoice-page, .official-page { box-shadow: none !important; margin: 0 auto !important; }
  `

  const html = buildPrintDocument({
    ...payload,
    designMode: false,
    selectedDesignId: undefined,
  })
    .replace("script-src 'unsafe-inline'", "script-src 'none'")
    .replace('</head>', `<style>${exportStyles}${extraStyles}</style></head>`)

  const parsedDocument = new DOMParser().parseFromString(html, 'text/html')
  for (const image of Array.from(parsedDocument.images)) {
    const source = image.getAttribute('src')
    if (source && !source.startsWith('data:') && !source.startsWith('blob:')) {
      image.dataset.exportSource = new URL(source, window.location.href).href
      image.removeAttribute('src')
    }
  }
  return `<!doctype html>${parsedDocument.documentElement.outerHTML}`
}

function waitForFrameLoad(frame: HTMLIFrameElement): Promise<void> {
  return new Promise((resolve, reject) => {
    const timeout = window.setTimeout(() => reject(new Error('导出页面加载超时，请重试。')), EXPORT_FRAME_LOAD_TIMEOUT_MS)
    frame.addEventListener(
      'load',
      () => {
        window.clearTimeout(timeout)
        resolve()
      },
      { once: true },
    )
  })
}

async function waitForDocumentAssets(frameDocument: Document): Promise<void> {
  await Promise.race([
    Promise.all([
      frameDocument.fonts?.ready ?? Promise.resolve(),
      Promise.all(Array.from(frameDocument.images).map(waitForImageToSettle)),
    ]).then(() => undefined),
    new Promise<void>((resolve) => window.setTimeout(resolve, EXPORT_ASSET_WAIT_TIMEOUT_MS)),
  ])
}

async function makeImagesCanvasReadable(frameDocument: Document, objectUrls: string[]): Promise<void> {
  const imagesBySource = new Map<string, HTMLImageElement[]>()
  const embeddedSources = new Set<string>()
  let totalDecodedPixels = 0

  for (const image of Array.from(frameDocument.images)) {
    const source = image.dataset.exportSource || image.currentSrc || image.src
    if (!source || source.startsWith('data:') || source.startsWith('blob:')) {
      ensureImageLoaded(image)
      if (source && !embeddedSources.has(source)) {
        embeddedSources.add(source)
        totalDecodedPixels += validateImageDimensions(image)
        if (totalDecodedPixels > EXPORT_IMAGES_MAX_TOTAL_PIXELS) {
          throw new Error('模板图片的总尺寸过大，无法在浏览器中安全导出。请压缩图片后重试。')
        }
      }
      continue
    }

    let url: URL
    try {
      url = new URL(source, window.location.href)
    } catch {
      throw new Error('模板中有无法识别的图片地址，请更换图片后重试。')
    }

    if (url.protocol !== 'http:' && url.protocol !== 'https:') {
      throw new Error('模板中的图片格式不支持导出，请改用“打印”。')
    }

    const matchingImages = imagesBySource.get(url.href) ?? []
    matchingImages.push(image)
    imagesBySource.set(url.href, matchingImages)
  }

  if (embeddedSources.size + imagesBySource.size > EXPORT_IMAGE_MAX_COUNT) {
    throw new Error('模板中的图片数量过多，无法在浏览器中安全导出。请减少图片后重试。')
  }

  let totalBytes = 0

  for (const source of imagesBySource.keys()) {
    let result: Awaited<ReturnType<typeof fetchImageObjectUrl>>
    try {
      result = await fetchImageObjectUrl(new URL(source))
    } catch (error) {
      if (error instanceof Error && error.message === 'image-too-large') {
        throw new Error('模板中的某张图片过大，无法在浏览器中安全导出。请压缩图片后重试。')
      }
      throw new Error('模板中的某张图片不允许浏览器导出。请改用“打印”，或更换为允许导出的图片地址。')
    }

    objectUrls.push(result.objectUrl)
    totalBytes += result.size

    if (totalBytes > EXPORT_IMAGES_MAX_TOTAL_BYTES) {
      throw new Error('模板图片总量过大，无法在浏览器中安全导出。请压缩图片后重试。')
    }

    const matchingImages = imagesBySource.get(source) ?? []
    try {
      await Promise.all(matchingImages.map(async (image) => {
        image.src = result.objectUrl
        await waitForImageToSettle(image)
        ensureImageLoaded(image)
      }))
    } catch {
      throw new Error('模板中的某张图片不允许浏览器导出。请改用“打印”，或更换为允许导出的图片地址。')
    }

    const firstImage = matchingImages[0]
    if (firstImage) {
      totalDecodedPixels += validateImageDimensions(firstImage)
      if (totalDecodedPixels > EXPORT_IMAGES_MAX_TOTAL_PIXELS) {
        throw new Error('模板图片的总尺寸过大，无法在浏览器中安全导出。请压缩图片后重试。')
      }
    }
  }
}

function validateImageDimensions(image: HTMLImageElement): number {
  const width = image.naturalWidth
  const height = image.naturalHeight
  const pixels = width * height
  if (
    width > EXPORT_IMAGE_MAX_DIMENSION_PX ||
    height > EXPORT_IMAGE_MAX_DIMENSION_PX ||
    pixels > EXPORT_IMAGE_MAX_PIXELS
  ) {
    throw new Error('模板中的某张图片尺寸过大，无法在浏览器中安全导出。请压缩图片后重试。')
  }
  return pixels
}

async function fetchImageObjectUrl(url: URL): Promise<{ objectUrl: string; size: number }> {
  const controller = new AbortController()
  const timeout = window.setTimeout(() => controller.abort(), EXPORT_IMAGE_FETCH_TIMEOUT_MS)

  try {
    const response = await fetch(url.href, {
      credentials: url.origin === window.location.origin ? 'same-origin' : 'omit',
      mode: 'cors',
      signal: controller.signal,
    })
    if (!response.ok) {
      throw new Error(`HTTP ${response.status}`)
    }
    const announcedBytes = Number(response.headers.get('content-length') ?? 0)
    if (Number.isFinite(announcedBytes) && announcedBytes > EXPORT_IMAGE_MAX_BYTES) {
      throw new Error('image-too-large')
    }

    const blob = await readResponseBlobWithLimit(response, EXPORT_IMAGE_MAX_BYTES)
    return { objectUrl: URL.createObjectURL(blob), size: blob.size }
  } finally {
    window.clearTimeout(timeout)
  }
}

async function readResponseBlobWithLimit(response: Response, limit: number): Promise<Blob> {
  if (!response.body) {
    const blob = await response.blob()
    if (blob.size > limit) {
      throw new Error('image-too-large')
    }
    return blob
  }

  const reader = response.body.getReader()
  const chunks: ArrayBuffer[] = []
  let size = 0

  try {
    while (true) {
      const result = await reader.read()
      if (result.done) {
        break
      }
      size += result.value.byteLength
      if (size > limit) {
        await reader.cancel()
        throw new Error('image-too-large')
      }
      chunks.push(Uint8Array.from(result.value).buffer)
    }
  } finally {
    reader.releaseLock()
  }

  return new Blob(chunks, { type: response.headers.get('content-type') || 'application/octet-stream' })
}

export function getExportPages(frameDocument: Document): HTMLElement[] {
  const pages = Array.from(frameDocument.querySelectorAll<HTMLElement>('.print-page, .invoice-page'))
  if (!pages.length) {
    throw new Error('没有找到可以导出的单据页面。')
  }
  return pages
}

function buildCanvasOptions(frameDocument: Document, scale: number) {
  return {
    allowTaint: false,
    backgroundColor: '#ffffff',
    logging: false,
    scale,
    useCORS: true,
    windowHeight: Math.max(frameDocument.documentElement.scrollHeight, 900),
    windowWidth: EXPORT_FRAME_WIDTH_PX,
  }
}

function calculateLongImageScale(width: number, height: number): number {
  return calculateSafeCanvasScale(
    width,
    height,
    LONG_IMAGE_PREFERRED_SCALE,
    LONG_IMAGE_MIN_SCALE,
    '单据内容过长，无法生成一张清晰长图。请减少勾选记录，或改用“导出 PDF”。',
  )
}

function calculateSafeCanvasScale(
  width: number,
  height: number,
  preferredScale: number,
  minimumScale: number,
  errorMessage: string,
): number {
  const dimensionScale = LONG_IMAGE_MAX_DIMENSION_PX / Math.max(width, height)
  const pixelScale = Math.sqrt(LONG_IMAGE_MAX_PIXELS / Math.max(width * height, 1))
  const scale = Math.min(preferredScale, dimensionScale, pixelScale)

  if (!Number.isFinite(scale) || scale < minimumScale) {
    throw new Error(errorMessage)
  }

  return scale
}

function waitForImageToSettle(image: HTMLImageElement): Promise<void> {
  if (image.complete) {
    return Promise.resolve()
  }

  return new Promise((resolve) => {
    image.addEventListener('load', () => resolve(), { once: true })
    image.addEventListener('error', () => resolve(), { once: true })
  })
}

function ensureImageLoaded(image: HTMLImageElement) {
  if (!image.complete || image.naturalWidth === 0 || image.naturalHeight === 0) {
    throw new Error('模板中的某张图片加载失败，请检查图片后重试。')
  }
}

function pixelsToMillimeters(pixels: number): number {
  return Math.max(1, (pixels * 25.4) / 96)
}

function buildLongImageFileName(payload: PiPrintPayload): string {
  return buildPdfFileName(payload).replace(/\.pdf$/i, '-long.png')
}

export function downloadBlob(blob: Blob, fileName: string) {
  const url = URL.createObjectURL(blob)
  const anchor = document.createElement('a')
  anchor.href = url
  anchor.download = fileName
  anchor.style.display = 'none'
  document.body.append(anchor)
  anchor.click()
  window.setTimeout(() => {
    anchor.remove()
    URL.revokeObjectURL(url)
  }, 60_000)
}

function canvasToBlob(canvas: HTMLCanvasElement, type: string): Promise<Blob> {
  return new Promise((resolve, reject) => {
    try {
      canvas.toBlob((blob) => {
        if (blob) {
          resolve(blob)
        } else {
          reject(new Error('浏览器没有生成图片文件，请重试。'))
        }
      }, type)
    } catch {
      reject(new Error('模板中的图片不允许浏览器导出，请改用“打印”。'))
    }
  })
}

function releaseCanvas(canvas: HTMLCanvasElement) {
  canvas.width = 1
  canvas.height = 1
}

function normalizeExportError(error: unknown, fallback: string): Error {
  if (error instanceof DOMException && error.name === 'SecurityError') {
    return new Error('模板中的图片不允许浏览器导出。请改用“打印”，或更换为允许导出的图片地址。')
  }
  if (error instanceof Error && /taint|cross-origin|security/i.test(error.message)) {
    return new Error('模板中的图片不允许浏览器导出。请改用“打印”，或更换为允许导出的图片地址。')
  }
  return error instanceof Error ? error : new Error(fallback)
}

function yieldToBrowser(): Promise<void> {
  return new Promise((resolve) => window.setTimeout(resolve, 0))
}
