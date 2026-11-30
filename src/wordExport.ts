// 导出可编辑的 Word（.docx）：把排好版的单据页面（和导出 PDF 用的是同一份渲染结果）
// 转成 Word 的段落、表格和图片。表格边框、列宽、字号、粗细、对齐、照片和印章尽量保留，
// 同事拿到文件可以直接在 Word / WPS 里修改内容。
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeightRule,
  HorizontalPositionRelativeFrom,
  ImageRun,
  LineRuleType,
  Packer,
  Paragraph,
  ShadingType,
  Tab,
  TabStopType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  TextWrappingType,
  VerticalAlign,
  VerticalPositionRelativeFrom,
  WidthType,
} from 'docx'
import type { ParagraphChild } from 'docx'
import {
  VECTOR_EXPORT_STYLES,
  downloadBlob,
  fitImageBox,
  getExportPages,
  parseCssColor,
  prepareExportFrame,
} from './localExport'
import { buildPdfFileName } from './printDocument'
import type { PiPrintPayload } from './types'

const PX_TO_TWIP = 15 // 1px = 0.75pt = 15 twip
const PX_TO_EMU = 9525
const PX_TO_HALF_POINT = 1.5
const PX_TO_EIGHTH_POINT = 6

type Block = Paragraph | Table
type Ctx = { view: Window; pageRect: DOMRect }

type BorderSpec = { style: (typeof BorderStyle)[keyof typeof BorderStyle]; size: number; color: string }

const NO_BORDER: BorderSpec = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' }

export async function exportWordDocument(payload: PiPrintPayload): Promise<void> {
  const blob = await buildWordBlob(payload)
  downloadBlob(blob, buildPdfFileName(payload).replace(/\.pdf$/i, '.docx'))
}

export async function buildWordBlob(payload: PiPrintPayload): Promise<Blob> {
  const frame = await prepareExportFrame(payload, VECTOR_EXPORT_STYLES)
  try {
    const view = frame.document.defaultView
    if (!view) throw new Error('导出页面初始化失败，请重试。')
    const pages = getExportPages(frame.document)

    const sections = pages.map((page) => {
      const pageRect = page.getBoundingClientRect()
      const content = (page.querySelector('.official-page-content') as HTMLElement | null) ?? page
      const contentRect = content.getBoundingClientRect()
      const contentStyle = view.getComputedStyle(content)
      const px = (value: string) => Number.parseFloat(value) || 0
      const margin = {
        top: Math.max(0, contentRect.top - pageRect.top + px(contentStyle.paddingTop)),
        right: Math.max(0, pageRect.right - contentRect.right + px(contentStyle.paddingRight)),
        bottom: Math.max(0, px(contentStyle.paddingBottom) + 20),
        left: Math.max(0, contentRect.left - pageRect.left + px(contentStyle.paddingLeft)),
      }
      const ctx: Ctx = { view, pageRect }
      const children = ensureEndsWithParagraph(convertChildren(content, ctx))
      const widthTwip = Math.round(pageRect.width * PX_TO_TWIP)
      return {
        properties: {
          page: {
            size: { width: widthTwip, height: Math.round((widthTwip * 297) / 210) },
            margin: {
              top: Math.round(margin.top * PX_TO_TWIP),
              right: Math.round(margin.right * PX_TO_TWIP),
              bottom: Math.round(margin.bottom * PX_TO_TWIP),
              left: Math.round(margin.left * PX_TO_TWIP),
              header: 0,
              footer: 0,
            },
          },
        },
        children,
      }
    })

    const doc = new Document({
      creator: '单据排版打印台',
      styles: {
        default: {
          document: {
            run: { font: 'Arial', size: 18 },
            paragraph: { spacing: { before: 0, after: 0 } },
          },
        },
      },
      sections,
    })
    return await Packer.toBlob(doc)
  } finally {
    frame.dispose()
  }
}

// ---------- 结构转换 ----------

function convertChildren(parent: Element, ctx: Ctx): Block[] {
  const blocks: Block[] = []
  let inline: ParagraphChild[] = []
  const flush = () => {
    if (inline.length) {
      blocks.push(makeParagraph(parent, inline, ctx))
      inline = []
    }
  }

  for (const node of Array.from(parent.childNodes)) {
    if (node.nodeType === 3) {
      inline.push(...textRuns(laidOutText(node as Text, parent, ctx), parent, ctx))
      continue
    }
    if (node.nodeType !== 1) continue
    const element = node as Element
    if (!isVisible(element, ctx.view)) continue
    if (isBlockLevel(element, ctx.view)) {
      flush()
      blocks.push(...convertBlock(element, ctx))
    } else {
      inline.push(...convertInline(element, ctx))
    }
  }
  flush()
  return blocks
}

function convertBlock(element: Element, ctx: Ctx): Block[] {
  const tag = element.localName
  if (tag === 'table') return [convertTable(element as HTMLTableElement, ctx)]
  if (tag === 'img') return [imageParagraph(element as HTMLImageElement, ctx)]
  if (tag === 'svg') {
    return [makeParagraph(element, textRuns(element.textContent ?? '', element, ctx), ctx)]
  }
  const horizontal = getHorizontalChildren(element, ctx)
  if (horizontal) return [layoutTable(element, horizontal, ctx)]

  const blocks = convertChildren(element, ctx)
  const border = getBorders(element, ctx.view)
  if (border && blocks.length && hasAnyBorder(border)) {
    // 带边框的文字块：包成一个单元格的表格，保留边框。
    return [singleCellTable(element, blocks, border, ctx)]
  }
  return blocks
}

function convertInline(element: Element, ctx: Ctx): ParagraphChild[] {
  const tag = element.localName
  if (tag === 'br') return [new TextRun({ text: '', break: 1 })]
  if (tag === 'img') {
    const run = imageRun(element as HTMLImageElement, ctx, false)
    return run ? [run] : []
  }
  if (tag === 'svg') return textRuns(element.textContent ?? '', element, ctx)
  const runs: ParagraphChild[] = []
  for (const node of Array.from(element.childNodes)) {
    if (node.nodeType === 3) {
      runs.push(...textRuns(laidOutText(node as Text, element, ctx), element, ctx))
    } else if (node.nodeType === 1 && isVisible(node as Element, ctx.view)) {
      runs.push(...convertInline(node as Element, ctx))
    }
  }
  return runs
}

/** flex / grid 里左右并排的子元素（例如两栏版式、左右对齐的文字），返回并排的子元素；否则 null。 */
function getHorizontalChildren(element: Element, ctx: Ctx): Element[] | null {
  const display = ctx.view.getComputedStyle(element).display
  if (!/flex|grid/.test(display)) return null
  const children = Array.from(element.children).filter((child) => isVisible(child, ctx.view))
  if (children.length < 2) return null
  const rects = children.map((child) => child.getBoundingClientRect())
  const firstTop = rects[0].top
  const sameRow = rects.every((rect) => Math.abs(rect.top - firstTop) < 4)
  const increasing = rects.every((rect, index) => index === 0 || rect.left >= rects[index - 1].left + 1)
  return sameRow && increasing ? children : null
}

function layoutTable(element: Element, children: Element[], ctx: Ctx): Table {
  const rect = element.getBoundingClientRect()
  const rects = children.map((child) => child.getBoundingClientRect())
  const widths = rects.map((childRect, index) => {
    const right = index < rects.length - 1 ? rects[index + 1].left : rect.right
    return Math.max(1, Math.round((right - (index === 0 ? rect.left : childRect.left)) * PX_TO_TWIP))
  })
  const cells = children.map(
    (child, index) =>
      new TableCell({
        width: { size: widths[index], type: WidthType.DXA },
        borders: { top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER },
        margins: { top: 0, bottom: 0, left: 0, right: 0, marginUnitType: WidthType.DXA },
        verticalAlign: VerticalAlign.TOP,
        children: ensureEndsWithParagraph(
          isBlockLevel(child, ctx.view) ? convertBlock(child, ctx) : [makeParagraph(child, convertInline(child, ctx), ctx)],
        ),
      }),
  )
  return new Table({
    rows: [new TableRow({ children: cells })],
    columnWidths: widths,
    width: { size: widths.reduce((sum, value) => sum + value, 0), type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    borders: noTableBorders(),
  })
}

function singleCellTable(element: Element, blocks: Block[], border: Record<string, BorderSpec>, ctx: Ctx): Table {
  const rect = element.getBoundingClientRect()
  const width = Math.max(1, Math.round(rect.width * PX_TO_TWIP))
  const style = ctx.view.getComputedStyle(element)
  return new Table({
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: width, type: WidthType.DXA },
            borders: border,
            margins: cellMargins(style),
            children: ensureEndsWithParagraph(blocks),
          }),
        ],
      }),
    ],
    columnWidths: [width],
    width: { size: width, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    borders: noTableBorders(),
  })
}

function convertTable(table: HTMLTableElement, ctx: Ctx): Table {
  const allRows = Array.from(table.rows ?? []).filter((row) => isVisible(row, ctx.view))
  // 高度几乎为 0 的占位行不导出，单元格按实际显示位置归到保留下来的行里。
  const rows = allRows.filter((row) => row.getBoundingClientRect().height >= 2)
  const keptRects = rows.map((row) => row.getBoundingClientRect())
  const cellsByRow: HTMLTableCellElement[][] = rows.map(() => [])
  allRows
    .flatMap((row) => Array.from(row.cells).filter((cell) => isVisible(cell, ctx.view)))
    .forEach((cell) => {
      const rect = cell.getBoundingClientRect()
      const index = keptRects.findIndex((rowRect) => rowRect.bottom > rect.top + 1)
      if (index >= 0) cellsByRow[index].push(cell)
    })
  cellsByRow.forEach((cells) => cells.sort((a, b) => a.getBoundingClientRect().left - b.getBoundingClientRect().left))

  // 用所有单元格的左右边界算出表格的网格列，这样合并单元格也能对上。
  const edges: number[] = []
  const addEdge = (value: number) => {
    if (!edges.some((edge) => Math.abs(edge - value) < 1.5)) edges.push(value)
  }
  cellsByRow.flat().forEach((cell) => {
    const rect = cell.getBoundingClientRect()
    addEdge(rect.left)
    addEdge(rect.right)
  })
  edges.sort((a, b) => a - b)
  const edgeIndex = (value: number) => {
    let best = 0
    edges.forEach((edge, index) => {
      if (Math.abs(edge - value) < Math.abs(edges[best] - value)) best = index
    })
    return best
  }
  const columnWidths = edges.slice(1).map((edge, index) => Math.max(1, Math.round((edge - edges[index]) * PX_TO_TWIP)))

  const rowRects = rows.map((row) => row.getBoundingClientRect())
  const tableRows = rows.map((_unused, rowIndex) => {
    const rowRect = rowRects[rowIndex]
    const cells = cellsByRow[rowIndex].map((cell) => {
      const rect = cell.getBoundingClientRect()
      const style = ctx.view.getComputedStyle(cell)
      const start = edgeIndex(rect.left)
      const end = edgeIndex(rect.right)
      const span = Math.max(1, end - start)
      // 跨行数按实际显示位置计算（模板里的 rowspan 属性不一定和显示一致）。
      const rowSpan = Math.max(
        1,
        rowRects.slice(rowIndex).filter((other) => other.top >= rect.top - 1.5 && other.bottom <= rect.bottom + 1.5).length,
      )
      const background = parseCssColor(style.backgroundColor)
      return new TableCell({
        width: { size: Math.max(1, Math.round(rect.width * PX_TO_TWIP)), type: WidthType.DXA },
        columnSpan: span > 1 ? span : undefined,
        rowSpan: rowSpan > 1 ? rowSpan : undefined,
        borders: getBorders(cell, ctx.view) ?? { top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER },
        margins: cellMargins(style),
        verticalAlign:
          style.verticalAlign === 'middle'
            ? VerticalAlign.CENTER
            : style.verticalAlign === 'bottom'
              ? VerticalAlign.BOTTOM
              : VerticalAlign.TOP,
        shading:
          background && background.a > 0.05 && !(background.r > 250 && background.g > 250 && background.b > 250)
            ? { fill: toHex(background), type: ShadingType.CLEAR, color: 'auto' }
            : undefined,
        children: ensureEndsWithParagraph(convertChildren(cell, ctx)),
      })
    })
    const row = rows[rowIndex]
    const isHeader =
      rowIndex === 0 &&
      rows.length > 2 &&
      (row.parentElement?.localName === 'thead' || (row.cells.length > 1 && Array.from(row.cells).every((cell) => cell.localName === 'th')))
    return new TableRow({
      // 明细表头在每一页顶部重复。
      tableHeader: isHeader || undefined,
      children: cells,
      height: { value: Math.max(1, Math.round(rowRect.height * PX_TO_TWIP)), rule: HeightRule.ATLEAST },
    })
  })

  // 每个单元格四边都是同样的线（普通网格表）时，表格本身也设成这条线：
  // 苹果的“预览 / Pages”只认表格级边框，Word / WPS 认单元格边框，两边都能显示。
  const allCellBorders = cellsByRow.flat().map((cell) => getBorders(cell, ctx.view))
  const first = allCellBorders[0]?.top
  const uniform =
    first &&
    first.style !== BorderStyle.NONE &&
    allCellBorders.every(
      (borders) =>
        borders &&
        [borders.top, borders.bottom, borders.left, borders.right].every(
          (border) => border.style === first.style && border.size === first.size && border.color === first.color,
        ),
    )

  return new Table({
    rows: tableRows,
    columnWidths,
    width: { size: columnWidths.reduce((sum, value) => sum + value, 0), type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    borders: uniform
      ? { top: first, bottom: first, left: first, right: first, insideHorizontal: first, insideVertical: first }
      : noTableBorders(),
  })
}

// ---------- 段落、文字、图片 ----------

function makeParagraph(owner: Element, children: ParagraphChild[], ctx: Ctx): Paragraph {
  const style = ctx.view.getComputedStyle(owner)
  const align = style.textAlign
  const lineHeight = Number.parseFloat(style.lineHeight)
  const contentWidth =
    owner.getBoundingClientRect().width -
    (Number.parseFloat(style.paddingLeft) || 0) -
    (Number.parseFloat(style.paddingRight) || 0)
  return new Paragraph({
    children: children.length ? children : [new TextRun({ text: '', size: fontHalfPoints(style) })],
    tabStops: contentWidth > 20 ? [{ type: TabStopType.RIGHT, position: Math.round((contentWidth - 6) * PX_TO_TWIP) }] : undefined,
    alignment:
      align === 'center'
        ? AlignmentType.CENTER
        : align === 'right' || align === 'end'
          ? AlignmentType.RIGHT
          : align === 'justify'
            ? AlignmentType.JUSTIFIED
            : AlignmentType.LEFT,
    spacing: {
      before: Math.round((Number.parseFloat(style.marginTop) || 0) * PX_TO_TWIP),
      after: Math.round((Number.parseFloat(style.marginBottom) || 0) * PX_TO_TWIP),
      ...(Number.isFinite(lineHeight) && lineHeight > 0
        ? { line: Math.round(lineHeight * PX_TO_TWIP), lineRule: LineRuleType.AT_LEAST }
        : {}),
    },
  })
}

/**
 * 模板里用一长串空格把文字“推”到下一行（如“需方：……      合同编号”）。浏览器里空格挂在行尾、
 * 后面的字换到下一行；Word 会把空格也排进去，结果在字中间断行。按浏览器的实际排版，
 * 后面的字已经换行的，就把这串空格换成换行。
 */
const RIGHT_TAB = '\uE000'

function laidOutText(node: Text, owner: Element, ctx: Ctx): string {
  const text = node.textContent ?? ''
  const preserve = /^pre|break-spaces/.test(ctx.view.getComputedStyle(owner).whiteSpace)
  // 不保留空格的样式里，只有 &nbsp; 连成的一串才会真的占位。
  const pattern = preserve ? /[ \u00a0]{4,}/g : /\u00a0[ \u00a0]{3,}/g
  if (!pattern.test(text)) return text
  pattern.lastIndex = 0
  const range = node.ownerDocument.createRange()
  const topAt = (index: number) => {
    range.setStart(node, index)
    range.setEnd(node, index + 1)
    const rect = range.getClientRects()[0]
    return rect ? rect.top : Number.NaN
  }
  return text.replace(pattern, (spaces, offset: number) => {
    const before = offset - 1
    const after = offset + spaces.length
    if (before < 0) return spaces
    const nextTop = after < text.length ? topAt(after) : nextTextTop(node)
    const lineHeight = Number.parseFloat(ctx.view.getComputedStyle(owner).fontSize) || 12
    if (nextTop - topAt(before) > lineHeight * 0.5) return '\n'
    // 同一行里用一长串空格把后面的字推到右边：换成右对齐制表位，Word 里字宽略有不同也不会断行。
    return spaces.length >= 10 && Number.isFinite(nextTop) ? RIGHT_TAB : spaces
  })
}

/** 这段文字之后下一个可见字符的位置（顶部 y）；找不到返回 NaN。 */
function nextTextTop(node: Text): number {
  const doc = node.ownerDocument
  const walker = doc.createTreeWalker(doc.body, 4)
  walker.currentNode = node
  const range = doc.createRange()
  for (let next = walker.nextNode(); next; next = walker.nextNode()) {
    const value = next.textContent ?? ''
    const index = value.search(/\S/)
    if (index < 0) continue
    range.setStart(next, index)
    range.setEnd(next, index + 1)
    const rect = range.getClientRects()[0]
    return rect ? rect.top : Number.NaN
  }
  return Number.NaN
}

function textRuns(rawText: string, styleElement: Element, ctx: Ctx): ParagraphChild[] {
  const style = ctx.view.getComputedStyle(styleElement)
  const preserve = /^pre|break-spaces/.test(style.whiteSpace)
  let text = rawText.replace(/\t/g, '    ').replace(/\u00a0/g, ' ')
  if (!preserve) {
    text = text.replace(/\s+/g, ' ')
    if (!text.trim()) return []
  }
  const color = parseCssColor(style.color)
  const options = {
    bold: Number.parseInt(style.fontWeight, 10) >= 600 || style.fontWeight === 'bold',
    italics: style.fontStyle === 'italic',
    underline: style.textDecorationLine.includes('underline') ? {} : undefined,
    size: fontHalfPoints(style),
    color: color && !(color.r < 30 && color.g < 30 && color.b < 30) ? toHex(color) : undefined,
  }
  return text.split('\n').map((line, index) => {
    const parts = line.split(RIGHT_TAB)
    if (parts.length === 1) return new TextRun({ text: line, break: index > 0 ? 1 : undefined, ...options })
    const children: (string | Tab)[] = []
    parts.forEach((part, partIndex) => {
      if (partIndex > 0) children.push(new Tab())
      if (part) children.push(part)
    })
    return new TextRun({ children, break: index > 0 ? 1 : undefined, ...options })
  })
}

function fontHalfPoints(style: CSSStyleDeclaration): number {
  const px = Number.parseFloat(style.fontSize) || 12
  return Math.max(2, Math.round(px * PX_TO_HALF_POINT))
}

function imageParagraph(image: HTMLImageElement, ctx: Ctx): Paragraph {
  const style = ctx.view.getComputedStyle(image)
  const floating = style.position === 'absolute' || style.position === 'fixed'
  const run = imageRun(image, ctx, floating)
  const parent = image.parentElement ?? image
  if (floating) {
    // 印章等浮动图片：放在一个很矮的段落里，图片本身按原位置浮在文字上方。
    return new Paragraph({
      children: run ? [run] : [],
      spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT },
    })
  }
  return makeParagraph(parent, run ? [run] : [], ctx)
}

function imageRun(image: HTMLImageElement, ctx: Ctx, floating: boolean): ImageRun | null {
  if (!image.naturalWidth || !image.naturalHeight) return null
  const rect = image.getBoundingClientRect()
  if (rect.width <= 0 || rect.height <= 0) return null
  const box = fitImageBox(image, rect, ctx.view)
  const isPng = floating || /^data:image\/png|\.png(\?|$)/i.test(image.currentSrc || image.src || '')
  const data = imageToBytes(image, box.width, box.height, isPng ? 'image/png' : 'image/jpeg')
  if (!data) return null
  const transformation = { width: Math.round(box.width), height: Math.round(box.height) }
  if (!floating) {
    return new ImageRun({ type: isPng ? 'png' : 'jpg', data, transformation })
  }
  const anchor = (image.parentElement ?? image).getBoundingClientRect()
  return new ImageRun({
    type: 'png',
    data,
    transformation,
    floating: {
      horizontalPosition: {
        relative: HorizontalPositionRelativeFrom.PAGE,
        offset: Math.round((box.left - ctx.pageRect.left) * PX_TO_EMU),
      },
      verticalPosition: {
        relative: VerticalPositionRelativeFrom.PARAGRAPH,
        offset: Math.round((box.top - anchor.top) * PX_TO_EMU),
      },
      allowOverlap: true,
      behindDocument: false,
      wrap: { type: TextWrappingType.NONE },
      zIndex: 10,
    },
  })
}

function imageToBytes(image: HTMLImageElement, width: number, height: number, type: string): Uint8Array | null {
  try {
    const scale = Math.min(1, (width * 3) / image.naturalWidth, (height * 3) / image.naturalHeight)
    const canvas = document.createElement('canvas')
    canvas.width = Math.max(1, Math.round(image.naturalWidth * scale))
    canvas.height = Math.max(1, Math.round(image.naturalHeight * scale))
    const context = canvas.getContext('2d')
    if (!context) return null
    if (type === 'image/jpeg') {
      context.fillStyle = '#ffffff'
      context.fillRect(0, 0, canvas.width, canvas.height)
    }
    context.drawImage(image, 0, 0, canvas.width, canvas.height)
    const dataUrl = canvas.toDataURL(type, 0.88)
    canvas.width = 0
    canvas.height = 0
    const base64 = dataUrl.slice(dataUrl.indexOf(',') + 1)
    const binary = atob(base64)
    const bytes = new Uint8Array(binary.length)
    for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index)
    return bytes
  } catch {
    return null
  }
}

// ---------- 样式工具 ----------

function getBorders(element: Element, view: Window): Record<'top' | 'bottom' | 'left' | 'right', BorderSpec> | null {
  const style = view.getComputedStyle(element)
  const side = (name: 'Top' | 'Bottom' | 'Left' | 'Right'): BorderSpec => {
    const width = Number.parseFloat(style.getPropertyValue(`border-${name.toLowerCase()}-width`)) || 0
    const lineStyle = style.getPropertyValue(`border-${name.toLowerCase()}-style`)
    const color = parseCssColor(style.getPropertyValue(`border-${name.toLowerCase()}-color`))
    if (width <= 0 || lineStyle === 'none' || lineStyle === 'hidden' || !color || color.a < 0.05) return NO_BORDER
    return {
      style:
        lineStyle === 'dashed'
          ? BorderStyle.DASHED
          : lineStyle === 'dotted'
            ? BorderStyle.DOTTED
            : lineStyle === 'double'
              ? BorderStyle.DOUBLE
              : BorderStyle.SINGLE,
      size: Math.max(2, Math.round(width * PX_TO_EIGHTH_POINT)),
      color: toHex(color),
    }
  }
  const borders = { top: side('Top'), bottom: side('Bottom'), left: side('Left'), right: side('Right') }
  return hasAnyBorder(borders) ? borders : null
}

function hasAnyBorder(borders: Record<string, BorderSpec>): boolean {
  return Object.values(borders).some((border) => border.style !== BorderStyle.NONE)
}

function cellMargins(style: CSSStyleDeclaration) {
  const twip = (value: string) => Math.max(0, Math.round((Number.parseFloat(value) || 0) * PX_TO_TWIP))
  return {
    top: twip(style.paddingTop),
    bottom: twip(style.paddingBottom),
    // Word 的字宽和浏览器略有差别，左右留白收窄一点，避免金额等短内容被挤成两行。
    left: Math.round(twip(style.paddingLeft) * 0.35),
    right: Math.round(twip(style.paddingRight) * 0.35),
    marginUnitType: WidthType.DXA,
  }
}

function noTableBorders() {
  return {
    top: NO_BORDER,
    bottom: NO_BORDER,
    left: NO_BORDER,
    right: NO_BORDER,
    insideHorizontal: NO_BORDER,
    insideVertical: NO_BORDER,
  }
}

function ensureEndsWithParagraph(blocks: Block[]): Block[] {
  if (!blocks.length || !(blocks[blocks.length - 1] instanceof Paragraph)) {
    return [...blocks, new Paragraph({ children: [], spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT } })]
  }
  return blocks
}

function isBlockLevel(element: Element, view: Window): boolean {
  if (element.localName === 'img') {
    const position = view.getComputedStyle(element).position
    return view.getComputedStyle(element).display === 'block' || position === 'absolute' || position === 'fixed'
  }
  if (['table', 'p', 'div', 'section', 'article', 'header', 'footer', 'ul', 'ol', 'li', 'h1', 'h2', 'h3', 'h4'].includes(element.localName)) {
    const display = view.getComputedStyle(element).display
    return !display.startsWith('inline') || display === 'inline-table' || display === 'inline-flex' || display === 'inline-grid'
  }
  const display = view.getComputedStyle(element).display
  return ['block', 'flex', 'grid', 'table', 'list-item'].includes(display)
}

function isVisible(element: Element, view: Window): boolean {
  const className = typeof element.className === 'string' ? element.className : ''
  if (/resizer|design-only|no-export/.test(className)) return false
  const style = view.getComputedStyle(element)
  return style.display !== 'none' && style.visibility !== 'hidden'
}

function toHex(color: { r: number; g: number; b: number }): string {
  return [color.r, color.g, color.b].map((value) => Math.round(value).toString(16).padStart(2, '0')).join('').toUpperCase()
}
