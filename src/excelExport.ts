// 导出 Excel（.xlsx）：Excel 专用的简化版式，不照搬打印版式。
// - 抬头、客户信息、条款等文字一行一条，上下排列（左右分栏的内容也改成上下）；
// - 明细表是规整的行列，数字是真正的数字，合计用 SUM 公式，改了数量/金额会自动重算；
// - 明细里的照片放进对应单元格，印章放在大致原来的位置。
import type { Workbook, Worksheet } from 'exceljs'
import { VECTOR_EXPORT_STYLES, downloadBlob, getExportPages, prepareExportFrame } from './localExport'
import { buildPdfFileName } from './printDocument'
import type { PiPrintPayload } from './types'

const PX_PER_CHAR = 7 // Excel 列宽 1 个字符约 7px
const SHEET_WIDTH_CHARS = 100 // A4 纵向、页边距窄时一页约能放下的宽度
const THIN = { style: 'thin' as const, color: { argb: 'FF333333' } }
const ALL_BORDERS = { top: THIN, left: THIN, bottom: THIN, right: THIN }

type Ctx = {
  view: Window
  workbook: Workbook
  sheet: Worksheet
  row: number // 下一行写在第几行（从 1 开始）
  cols: number // 总列数
  colWidthsPx: number[]
  contentLeft: number
  contentWidth: number
  detail: HTMLTableElement | null
  amountCell: string | null // 明细“金额 / 总值”合计所在单元格，例如 G15
  amountFormat: string | null
  rowSources: { row: number; rect: DOMRect }[] // 每一行内容在原页面上的位置，用来摆放印章
  floating: HTMLImageElement[]
  hasSumRow: boolean // 明细已经有公式合计行
}

export async function exportExcelDocument(payload: PiPrintPayload): Promise<void> {
  const blob = await buildExcelBlob(payload)
  downloadBlob(blob, buildPdfFileName(payload).replace(/\.pdf$/i, '.xlsx'))
}

export async function buildExcelBlob(payload: PiPrintPayload): Promise<Blob> {
  const ExcelJS = (await import('exceljs')).default
  const frame = await prepareExportFrame(payload, VECTOR_EXPORT_STYLES)
  try {
    const view = frame.document.defaultView
    if (!view) throw new Error('导出页面初始化失败，请重试。')
    const workbook = new ExcelJS.Workbook()
    workbook.creator = '单据排版打印台'
    const pages = getExportPages(frame.document)
    pages.forEach((page, index) => {
      const content = (page.querySelector('.official-page-content') as HTMLElement | null) ?? page
      const name = pages.length > 1 ? `单据${index + 1}` : '单据'
      buildSheet(workbook, workbook.addWorksheet(name), content, view)
    })
    const buffer = await workbook.xlsx.writeBuffer()
    return new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
  } finally {
    frame.dispose()
  }
}

// ---------- 整张表 ----------

function buildSheet(workbook: Workbook, sheet: Worksheet, content: HTMLElement, view: Window) {
  const contentRect = content.getBoundingClientRect()
  const detail = findDetailTable(content, view)
  const grid = detail ? tableGrid(detail, view) : null
  const colWidthsPx = grid ? grid.widths : [contentRect.width / 8, ...Array(7).fill(contentRect.width / 8)]
  const cols = colWidthsPx.length
  const totalPx = colWidthsPx.reduce((sum, value) => sum + value, 0) || 1

  colWidthsPx.forEach((px, index) => {
    sheet.getColumn(index + 1).width = Math.max(4, Math.round(((px / totalPx) * SHEET_WIDTH_CHARS) * 10) / 10)
  })
  sheet.properties.defaultRowHeight = 16
  sheet.pageSetup = {
    paperSize: 9,
    orientation: 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 },
    horizontalCentered: true,
  }

  const ctx: Ctx = {
    view,
    workbook,
    sheet,
    row: 1,
    cols,
    colWidthsPx: colWidthsPx.map((px) => (px / totalPx) * SHEET_WIDTH_CHARS * PX_PER_CHAR),
    contentLeft: contentRect.left,
    contentWidth: contentRect.width || 1,
    detail,
    amountCell: null,
    amountFormat: null,
    rowSources: [],
    floating: [],
    hasSumRow: false,
  }
  walk(content, ctx)
  ctx.floating.forEach((image) => placeFloatingImage(image, ctx))
}

/** 明细表：至少 4 列的表格里，行数 × 列数最大的那个。 */
function findDetailTable(content: HTMLElement, view: Window): HTMLTableElement | null {
  let best: HTMLTableElement | null = null
  let bestScore = 0
  content.querySelectorAll('table').forEach((table) => {
    if (!isVisible(table, view)) return
    const rows = Array.from(table.rows).filter((row) => isVisible(row, view))
    const cols = Math.max(0, ...rows.map((row) => row.cells.length))
    if (cols < 4 || rows.length < 2) return
    const score = rows.length * cols
    if (score > bestScore) {
      best = table
      bestScore = score
    }
  })
  return best
}

// ---------- 按顺序把页面内容写进表格 ----------

function walk(element: Element, ctx: Ctx) {
  if (!isVisible(element, ctx.view)) return
  if (element === ctx.detail) {
    writeDetail(element as HTMLTableElement, ctx)
    return
  }
  const tag = element.localName
  if (tag === 'img') {
    placeLooseImage(element as HTMLImageElement, ctx)
    return
  }
  if (tag === 'table') {
    // 其他表格（抬头、客户信息、签字栏等）：每个格子的内容上下排列。
    // 左右分栏的（例如“供方 | 需方”）先写完左栏再写右栏，内容不会交错。
    const rows = Array.from((element as HTMLTableElement).rows).filter((row) => isVisible(row, ctx.view))
    const cells = rows.flatMap((row) => Array.from(row.cells).filter((cell) => isVisible(cell, ctx.view)))
    // 模板自带的“TOTAL | 数字 | 数字…”合计表：明细下面已经有公式合计行了，就不再重复。
    if (
      ctx.hasSumRow &&
      rows.length === 1 &&
      cells.length >= 2 &&
      TOTAL_LABEL_RE.test(textOf(cells[0])) &&
      cells.slice(1).every((cell) => !textOf(cell) || parseNumber(textOf(cell)))
    ) {
      return
    }
    const columns = new Map<number, HTMLTableCellElement[]>()
    cells.forEach((cell) => {
      const left = Math.round(cell.getBoundingClientRect().left)
      const key = Array.from(columns.keys()).find((value) => Math.abs(value - left) < 3) ?? left
      columns.set(key, [...(columns.get(key) ?? []), cell])
    })
    const sameWidth = cells.every((cell) => cell.colSpan === 1)
    if (columns.size >= 2 && sameWidth) {
      Array.from(columns.keys())
        .sort((a, b) => a - b)
        .forEach((key) =>
          columns
            .get(key)!
            .sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top)
            .forEach((cell) => walk(cell, ctx)),
        )
    } else {
      cells.forEach((cell) => walk(cell, ctx))
    }
    return
  }
  const blockChildren = Array.from(element.children).filter((child) => isBlockish(child, ctx.view))
  const hasDirectText = Array.from(element.childNodes).some(
    (node) => node.nodeType === 3 && (node.textContent ?? '').trim(),
  )
  if (blockChildren.length && !hasDirectText) {
    for (const child of Array.from(element.children)) walk(child, ctx)
    return
  }
  if (blockChildren.length) {
    // 文字和块混在一起：块单独处理，零散文字整体写一行。
    for (const child of Array.from(element.childNodes)) {
      if (child.nodeType === 1) walk(child as Element, ctx)
      else if (child.nodeType === 3 && (child.textContent ?? '').trim()) writeText(child.textContent ?? '', element, ctx)
    }
    return
  }
  writeText((element as HTMLElement).innerText ?? element.textContent ?? '', element, ctx)
  element.querySelectorAll('img').forEach((image) => placeLooseImage(image as HTMLImageElement, ctx))
}

function writeText(raw: string, owner: Element, ctx: Ctx) {
  const style = ctx.view.getComputedStyle(owner)
  // 字号取这段文字里实际显示的最大字号（模板常把大字号写在里面的 span 上）。
  let fontPx = Number.parseFloat(style.fontSize) || 12
  const bold = Number.parseInt(style.fontWeight, 10) >= 600 || style.fontWeight === 'bold'
  owner.querySelectorAll('*').forEach((child) => {
    const hasText = Array.from(child.childNodes).some((node) => node.nodeType === 3 && (node.textContent ?? '').trim())
    if (!hasText) return
    const childStyle = ctx.view.getComputedStyle(child)
    fontPx = Math.max(fontPx, Number.parseFloat(childStyle.fontSize) || 0)
  })
  const align = style.textAlign === 'center' ? 'center' : style.textAlign === 'right' || style.textAlign === 'end' ? 'right' : 'left'
  const lines = raw
    .replace(/\u00a0/g, ' ')
    .replace(/\t/g, ' ')
    .split('\n')
    .map((line) => line.replace(/ {2,}/g, (spaces) => (spaces.length >= 10 ? '    ' : spaces)).trim())
    .filter(Boolean)
  const ownerRect = owner.getBoundingClientRect()
  for (const line of lines) {
    const rowNumber = ctx.row++
    ctx.rowSources.push({ row: rowNumber, rect: ownerRect })
    const row = ctx.sheet.getRow(rowNumber)
    const cell = row.getCell(1)
    const totalMatch = line.match(/^(TOTAL|合计|总计)\s*[:：]\s*[¥$€]?\s*[\d,]+(\.\d+)?$/i)
    if (totalMatch && ctx.amountCell) {
      // “TOTAL: ¥xxx” 这类文字：写成标签 + 公式，引用明细合计。
      cell.value = `${totalMatch[1]}:`
      cell.font = { name: 'Arial', size: 10, bold: true }
      // 金额放在最后两列（合并），避免列窄显示不全。
      const valueCol = Math.max(2, ctx.cols - 1)
      const valueCell = row.getCell(valueCol)
      valueCell.value = { formula: ctx.amountCell, result: undefined }
      if (ctx.amountFormat) valueCell.numFmt = ctx.amountFormat
      valueCell.font = { name: 'Arial', size: 10, bold: true }
      valueCell.alignment = { horizontal: 'right', vertical: 'middle' }
      if (valueCol > 2) ctx.sheet.mergeCells(rowNumber, 1, rowNumber, valueCol - 1)
      if (ctx.cols > valueCol) ctx.sheet.mergeCells(rowNumber, valueCol, rowNumber, ctx.cols)
      row.height = 18
      continue
    }
    cell.value = line
    const size = Math.round(Math.min(18, Math.max(9, fontPx * 0.75)))
    const title = size >= 12
    cell.font = { name: 'Arial', size: title ? Math.max(size, 14) : size, bold: bold || title }
    cell.alignment = { horizontal: title ? 'center' : align, vertical: 'middle', wrapText: true }
    if (ctx.cols > 1) ctx.sheet.mergeCells(rowNumber, 1, rowNumber, ctx.cols)
    // 合并单元格不会自动加高，按字数估算行数。
    const widthChars = ctx.colWidthsPx.reduce((sum, px) => sum + px, 0) / PX_PER_CHAR
    const lineChars = textWidthChars(line) * (size / 10)
    const linesNeeded = Math.max(1, Math.ceil(lineChars / Math.max(10, widthChars - 2)))
    row.height = Math.max(16, linesNeeded * size * 1.45)
  }
}

// ---------- 明细表 ----------

type GridCell = { cell: HTMLTableCellElement; row: number; col: number; colSpan: number; rowSpan: number }

function tableGrid(table: HTMLTableElement, view: Window) {
  const rows = Array.from(table.rows).filter((row) => isVisible(row, view) && row.getBoundingClientRect().height >= 2)
  const edges: number[] = []
  const addEdge = (value: number) => {
    if (!edges.some((edge) => Math.abs(edge - value) < 1.5)) edges.push(value)
  }
  rows.forEach((row) =>
    Array.from(row.cells).forEach((cell) => {
      const rect = cell.getBoundingClientRect()
      addEdge(rect.left)
      addEdge(rect.right)
    }),
  )
  edges.sort((a, b) => a - b)
  const edgeIndex = (value: number) => {
    let best = 0
    edges.forEach((edge, index) => {
      if (Math.abs(edge - value) < Math.abs(edges[best] - value)) best = index
    })
    return best
  }
  const rowRects = rows.map((row) => row.getBoundingClientRect())
  const cells: GridCell[] = []
  rows.forEach((row, rowIndex) => {
    Array.from(row.cells).forEach((cell) => {
      if (!isVisible(cell, view)) return
      const rect = cell.getBoundingClientRect()
      const col = edgeIndex(rect.left)
      const end = edgeIndex(rect.right)
      const rowSpan = Math.max(
        1,
        rowRects.slice(rowIndex).filter((other) => other.top >= rect.top - 1.5 && other.bottom <= rect.bottom + 1.5).length,
      )
      cells.push({ cell, row: rowIndex, col, colSpan: Math.max(1, end - col), rowSpan })
    })
  })
  const widths = edges.slice(1).map((edge, index) => Math.max(1, edge - edges[index]))
  return { rows, rowRects, cells, widths }
}

const NUMBER_RE = /^([¥$€]|RMB|USD)?\s?(-?[\d,]*\d(\.\d+)?)$/
const SUM_HEADER_RE = /合计|金额|总值|总价|总额|小计|TOTAL|AMOUNT|QUANTITY|数量|WEIGHT|重量|VOLUME|体积|PACKAGES|件数|箱数/i
const NOT_SUM_HEADER_RE = /单价|PRICE|编号|NO\.?$/i
const AMOUNT_HEADER_RE = /金额|总值|总价|总额|SUB\s*TOTAL|AMOUNT/i
const TOTAL_LABEL_RE = /^(合\s*计|总\s*计|TOTAL)/i

function parseNumber(text: string): { value: number; format: string } | null {
  const match = text.replace(/\s+/g, ' ').trim().match(NUMBER_RE)
  if (!match) return null
  const digits = match[2]
  const value = Number(digits.replace(/,/g, ''))
  if (!Number.isFinite(value)) return null
  const decimals = match[3] ? match[3].length - 1 : 0
  const body = `${digits.includes(',') ? '#,##0' : '0'}${decimals ? `.${'0'.repeat(decimals)}` : ''}`
  const prefix = match[1] ? `"${match[1]}"` : ''
  return { value, format: prefix + body }
}

function colLetter(col: number): string {
  let letters = ''
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters
  return letters
}

function writeDetail(table: HTMLTableElement, ctx: Ctx) {
  const grid = tableGrid(table, ctx.view)
  const startRow = ctx.row
  // 表头：第一行（或全部是 th 的行）。
  const headerRows = new Set<number>([0])
  grid.rows.forEach((row, index) => {
    if (index > 0 && row.parentElement?.localName === 'thead') headerRows.add(index)
  })
  const totalRows = new Set<number>()
  grid.cells.forEach((item) => {
    if (item.col === 0 && TOTAL_LABEL_RE.test(textOf(item.cell))) totalRows.add(item.row)
  })
  const dataRows = grid.rows.map((_unused, index) => index).filter((index) => !headerRows.has(index) && !totalRows.has(index))
  const firstData = dataRows.length ? startRow + dataRows[0] : startRow
  const lastData = dataRows.length ? startRow + dataRows[dataRows.length - 1] : startRow

  // 每列的表头文字和“数据行是否都是数字”，用来决定合计公式。
  const headerText: string[] = Array(ctx.cols).fill('')
  grid.cells.forEach((item) => {
    // 去掉空格，“金 额”“单 价”这类表头也能认出来；英文单词之间留一个空格。
    if (headerRows.has(item.row)) headerText[item.col] += ` ${textOf(item.cell).replace(/\s+(?=[^A-Za-z])|(?<=[^A-Za-z])\s+/g, '')}`
  })
  const numericCols = new Map<number, string>()
  for (let col = 0; col < ctx.cols; col += 1) {
    const values = grid.cells.filter((item) => item.col === col && item.colSpan === 1 && dataRows.includes(item.row))
    if (!values.length) continue
    const parsed = values.map((item) => parseNumber(textOf(item.cell)))
    if (parsed.every(Boolean)) numericCols.set(col, parsed[0]!.format)
  }

  const sumCols = Array.from(numericCols.keys()).filter(
    (col) => SUM_HEADER_RE.test(headerText[col]) && !NOT_SUM_HEADER_RE.test(headerText[col].trim()),
  )
  /** 写一行“合计 TOTAL”：数量、金额等列用 SUM 公式。 */
  const writeSumRow = (rowNumber: number) => {
    // 只合计这一行上面的明细行，避免公式引用到自己。
    const above = dataRows.map((index) => startRow + index).filter((excelRow) => excelRow < rowNumber)
    const first = above.length ? above[0] : firstData
    const last = above.length ? above[above.length - 1] : lastData
    const row = ctx.sheet.getRow(rowNumber)
    const labelEnd = Math.max(1, Math.min(...sumCols))
    const label = row.getCell(1)
    label.value = '合计 TOTAL'
    label.font = { name: 'Arial', size: 9, bold: true }
    label.alignment = { horizontal: 'center', vertical: 'middle' }
    for (let col = 1; col <= ctx.cols; col += 1) row.getCell(col).border = ALL_BORDERS
    if (labelEnd > 1) ctx.sheet.mergeCells(rowNumber, 1, rowNumber, labelEnd)
    for (const col of sumCols) {
      const cell = row.getCell(col + 1)
      const letter = colLetter(col + 1)
      cell.value = { formula: `SUM(${letter}${first}:${letter}${last})`, result: undefined }
      cell.numFmt = numericCols.get(col) ?? 'General'
      cell.font = { name: 'Arial', size: 9, bold: true }
      cell.alignment = { horizontal: 'right', vertical: 'middle' }
      if (AMOUNT_HEADER_RE.test(headerText[col])) {
        ctx.amountCell = `${letter}${rowNumber}`
        ctx.amountFormat = cell.numFmt
      }
    }
    row.height = 18
    ctx.hasSumRow = true
  }

  const imageRows = new Map<number, number>()
  let placedSum = false
  for (const item of grid.cells) {
    const excelRow = startRow + item.row
    // 整行合并成一格的合计（如“合计：¥243,500.00”）：改成带公式的合计行。
    if (totalRows.has(item.row) && item.colSpan >= ctx.cols - 1 && sumCols.length && dataRows.length && !placedSum) {
      writeSumRow(excelRow)
      placedSum = true
      continue
    }
    const excelCol = item.col + 1
    const cell = ctx.sheet.getRow(excelRow).getCell(excelCol)
    const text = textOf(item.cell)
    const isHeader = headerRows.has(item.row)
    const isTotal = totalRows.has(item.row)
    const number = !isHeader ? parseNumber(text) : null
    const sumFormat = numericCols.get(item.col)
    if (isTotal && item.col > 0 && sumFormat && dataRows.length) {
      const range = `${colLetter(excelCol)}${firstData}:${colLetter(excelCol)}${lastData}`
      cell.value = { formula: `SUM(${range})`, result: number?.value }
      placedSum = true
      ctx.hasSumRow = true
      cell.numFmt = number?.format ?? sumFormat
      if (AMOUNT_HEADER_RE.test(headerText[item.col])) {
        ctx.amountCell = `${colLetter(excelCol)}${excelRow}`
        ctx.amountFormat = cell.numFmt
      }
    } else if (number) {
      cell.value = number.value
      cell.numFmt = number.format
    } else {
      cell.value = text
    }
    cell.font = { name: 'Arial', size: 9, bold: isHeader || isTotal }
    cell.alignment = {
      vertical: 'top',
      horizontal: isHeader ? 'center' : number ? 'right' : 'left',
      wrapText: true,
    }
    cell.border = ALL_BORDERS
    if (isHeader) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFEFEF' } }
    if (item.colSpan > 1 || item.rowSpan > 1) {
      ctx.sheet.mergeCells(excelRow, excelCol, excelRow + item.rowSpan - 1, excelCol + item.colSpan - 1)
    }
    // 明细照片：放进这个格子。
    const image = item.cell.querySelector('img') as HTMLImageElement | null
    if (image && isVisible(image, ctx.view)) {
      const height = addCellImage(image, excelRow, excelCol, item.colSpan, ctx)
      if (height) imageRows.set(excelRow, Math.max(imageRows.get(excelRow) ?? 0, height))
    }
  }

  // 行高：文字按估算，照片行按照片高度。
  grid.rows.forEach((_unused, index) => {
    const excelRow = startRow + index
    let lines = 1
    grid.cells
      .filter((item) => item.row === index && item.rowSpan === 1)
      .forEach((item) => {
        const widthChars =
          ctx.colWidthsPx.slice(item.col, item.col + item.colSpan).reduce((sum, px) => sum + px, 0) / PX_PER_CHAR
        const textLines = textOf(item.cell)
          .split('\n')
          .reduce((sum, line) => sum + Math.max(1, Math.ceil((textWidthChars(line) * 0.78) / Math.max(4, widthChars - 1))), 0)
        lines = Math.max(lines, textLines)
      })
    const textHeight = lines * 11.5 + 4
    const imageHeight = imageRows.get(excelRow) ?? 0
    ctx.sheet.getRow(excelRow).height = Math.max(16, textHeight, imageHeight ? imageHeight * 0.75 + 6 : 0)
  })

  grid.rowRects.forEach((rect, index) => ctx.rowSources.push({ row: startRow + index, rect }))
  ctx.row = startRow + grid.rows.length

  // 明细里没有合计行：自动加一行合计（只对金额、数量、重量、体积、件数等列）。
  if (!placedSum && dataRows.length && sumCols.length) {
    writeSumRow(ctx.row++)
  }
}

// ---------- 图片 ----------

function imageData(image: HTMLImageElement, maxWidth: number, maxHeight: number, png: boolean): string | null {
  try {
    const naturalWidth = image.naturalWidth || maxWidth
    const naturalHeight = image.naturalHeight || maxHeight
    const scale = Math.min(1, (maxWidth * 2) / naturalWidth, (maxHeight * 2) / naturalHeight)
    const canvas = image.ownerDocument.createElement('canvas')
    canvas.width = Math.max(1, Math.round(naturalWidth * scale))
    canvas.height = Math.max(1, Math.round(naturalHeight * scale))
    const context = canvas.getContext('2d')
    if (!context) return null
    if (!png) {
      context.fillStyle = '#ffffff'
      context.fillRect(0, 0, canvas.width, canvas.height)
    }
    context.drawImage(image, 0, 0, canvas.width, canvas.height)
    return canvas.toDataURL(png ? 'image/png' : 'image/jpeg', 0.88)
  } catch {
    return null
  }
}

/** 照片放进单元格，返回占用的高度（px）。 */
function addCellImage(image: HTMLImageElement, row: number, col: number, colSpan: number, ctx: Ctx): number {
  const cellWidth = ctx.colWidthsPx.slice(col - 1, col - 1 + colSpan).reduce((sum, px) => sum + px, 0)
  const rect = image.getBoundingClientRect()
  const ratio = rect.width > 0 && rect.height > 0 ? rect.height / rect.width : 0.75
  const width = Math.max(20, Math.min(cellWidth - 6, 150))
  const height = Math.round(width * ratio)
  const data = imageData(image, width, height, false)
  if (!data) return 0
  const id = ctx.workbook.addImage({ base64: data, extension: 'jpeg' })
  ctx.sheet.addImage(id, {
    tl: { col: col - 1 + 0.05, row: row - 1 + 0.05 },
    ext: { width, height },
    editAs: 'oneCell',
  })
  return height
}

/** 印章等：按原来的横向位置放在当前行附近，浮在表格上方。 */
function placeLooseImage(image: HTMLImageElement, ctx: Ctx) {
  if (!isVisible(image, ctx.view)) return
  const rect = image.getBoundingClientRect()
  if (rect.width < 8 || rect.height < 8) return
  const style = ctx.view.getComputedStyle(image)
  const floating = style.position === 'absolute' || style.position === 'fixed'
  if (floating) {
    // 印章最后再放：按它在原页面上盖住的内容，找到对应的行。
    if (!ctx.floating.includes(image)) ctx.floating.push(image)
    return
  }
  const scale = (ctx.colWidthsPx.reduce((sum, px) => sum + px, 0) || 1) / ctx.contentWidth
  const width = Math.round(rect.width * scale)
  const height = Math.round(rect.height * scale)
  const data = imageData(image, width, height, true)
  if (!data) return
  // 横向：按原位置换算成第几列。
  const x = (rect.left - ctx.contentLeft) * scale
  let col = 0
  let acc = 0
  while (col < ctx.cols - 1 && acc + ctx.colWidthsPx[col] < x) {
    acc += ctx.colWidthsPx[col]
    col += 1
  }
  const colOffset = ctx.colWidthsPx[col] ? Math.max(0, (x - acc) / ctx.colWidthsPx[col]) : 0
  const id = ctx.workbook.addImage({ base64: data, extension: 'png' })
  ctx.sheet.addImage(id, { tl: { col: col + Math.min(0.95, colOffset), row: ctx.row - 1 }, ext: { width, height } })
  ctx.row += Math.max(1, Math.ceil(height / 20))
}

function placeFloatingImage(image: HTMLImageElement, ctx: Ctx) {
  const rect = image.getBoundingClientRect()
  const scale = (ctx.colWidthsPx.reduce((sum, px) => sum + px, 0) || 1) / ctx.contentWidth
  const width = Math.round(rect.width * scale)
  const height = Math.round(rect.height * scale)
  const data = imageData(image, width, height, true)
  if (!data) return
  // 竖向：印章上沿压着的那一行（原页面里包含这个位置、且横向也重叠的内容）。
  const top = rect.top + rect.height * 0.15
  const centerX = rect.left + rect.width / 2
  const hit =
    ctx.rowSources.find(
      (source) =>
        source.rect.top <= top && source.rect.bottom >= top && source.rect.left <= centerX && source.rect.right >= centerX,
    ) ??
    ctx.rowSources.find((source) => source.rect.top <= top && source.rect.bottom >= top) ??
    ctx.rowSources.reduce<{ row: number; rect: DOMRect } | null>(
      (best, source) => (!best || Math.abs(source.rect.top - top) < Math.abs(best.rect.top - top) ? source : best),
      null,
    )
  const anchorRow = hit ? hit.row : Math.max(1, ctx.row - 1)
  const x = (rect.left - ctx.contentLeft) * scale
  let col = 0
  let acc = 0
  while (col < ctx.cols - 1 && acc + ctx.colWidthsPx[col] < x) {
    acc += ctx.colWidthsPx[col]
    col += 1
  }
  const colOffset = ctx.colWidthsPx[col] ? Math.max(0, (x - acc) / ctx.colWidthsPx[col]) : 0
  const id = ctx.workbook.addImage({ base64: data, extension: 'png' })
  ctx.sheet.addImage(id, { tl: { col: col + Math.min(0.95, colOffset), row: anchorRow - 1 }, ext: { width, height } })
}

// ---------- 小工具 ----------

function textOf(element: Element): string {
  return ((element as HTMLElement).innerText ?? element.textContent ?? '')
    .replace(/\u00a0/g, ' ')
    .split('\n')
    .map((line) => line.replace(/[ \t]+/g, ' ').trim())
    .filter(Boolean)
    .join('\n')
}

/** 估算文字宽度（按英文字符计，中文算 2 个）。 */
function textWidthChars(text: string): number {
  let width = 0
  for (const char of text) width += /[⺀-￿]/.test(char) ? 2 : 1
  return width
}

function isVisible(element: Element, view: Window): boolean {
  const style = view.getComputedStyle(element)
  if (style.display === 'none' || style.visibility === 'hidden') return false
  return true
}

function isBlockish(element: Element, view: Window): boolean {
  if (!isVisible(element, view)) return false
  const display = view.getComputedStyle(element).display
  return !/^inline($|-block|-flex)?$/.test(display) || element.localName === 'table' || element.localName === 'img'
}

