import { bitable, ImageQuality, ui, viewCheckers } from '@lark-base-open/js-sdk'
import type { IFieldMeta, IOpenCellValue, ITable, IView } from '@lark-base-open/js-sdk'
import {
  DOCUMENT_KIND_LABELS,
  EXPECTED_BASE_NAME,
  ITEM_FIELD_LABELS,
  LINKED_ITEMS_FIELD_NAME,
  MAIN_FIELD_LABELS,
  MAX_PI_DOCUMENTS_PER_BATCH,
  PI_ITEM_TABLE_NAME,
  PI_MAIN_TABLE_NAME,
  DEFAULT_TEST_TEMPLATE,
} from './piConfig'
import {
  type DataSourceSchema,
  type OfficialPrintDocumentData,
  type OfficialPrintValue,
  type PiItemFieldKey,
  type PiMainFieldKey,
  type PiPrintDocument,
  type PiPrintFields,
  type PiPrintItem,
  type PiPrintPayload,
  type PiSnapshot,
  type PrintTemplate,
  type ValidationIssue,
} from './types'

type FieldIdMap<T extends string> = Record<T, string | null>

type TableContext = {
  mainTable: ITable
  itemTable: ITable
  view: IView
  mainTableId: string
  mainTableName: string
  itemTableId: string
  itemTableName: string
  viewId: string
  viewName: string
}

const EMPTY_MAIN_FIELDS: PiPrintFields = {
  customerInvoiceTitle: '',
  invoiceNo: '',
  invoiceDate: '',
  totalWithCurrency: '',
  sayAmount: '',
  paymentTerms: '',
  priceTerms: '',
  productionTime: '',
  portOfDeparture: '',
  portOfDestination: '',
  bankInformation: '',
}

const OFFICIAL_MAIN_FIELD_ALIASES: Record<PiMainFieldKey, readonly string[]> = {
  customerInvoiceTitle: [
    'customerInvoiceTitle',
    'customer',
    'buyer',
    '客户发票抬头',
    '客户抬头',
    '客户',
    '买方',
  ],
  invoiceNo: [
    'invoiceNo',
    'invoiceNumber',
    'orderNo',
    'piNo',
    'contractNo',
    '单据号',
    '发票号',
    '订单号',
    'PI号',
    '合同编号',
  ],
  invoiceDate: [
    'invoiceDate',
    'date',
    '单据日期',
    '发票日期',
    '签订时间',
    '发票箱单日期',
    '文本 4',
    '日期',
  ],
  totalWithCurrency: [
    'totalWithCurrency',
    'total',
    'amount',
    '总计代币种',
    '发票金额带币种',
    '总值',
    '总计',
    '总金额',
    '金额',
    '件数英文',
  ],
  sayAmount: [
    'sayAmount',
    'amountInWords',
    'SAY',
    '金额大写',
    '发票金额大写',
    '净重计算',
  ],
  paymentTerms: [
    'paymentTerms',
    'paymentTerm',
    'Payment Terms',
    'Payment Term',
    '付款条款',
    '支付条款',
    '毛重计算',
  ],
  priceTerms: [
    'priceTerms',
    'priceTerm',
    'tradeTerms',
    'Price Terms',
    'Price Term',
    '价格条款',
    '贸易条款',
    '体积计算',
  ],
  productionTime: [
    'productionTime',
    'leadTime',
    'Production Time',
    '生产时间',
    '交期',
    '件数计算',
  ],
  portOfDeparture: [
    'portOfDeparture',
    'departurePort',
    'Port of departure',
    'Port of Departure',
    '起运港',
  ],
  portOfDestination: [
    'portOfDestination',
    'destinationPort',
    'Port of destination',
    'Port of Destination',
    '目的港',
  ],
  bankInformation: ['bankInformation', 'bankInfo', '银行信息'],
}

const OFFICIAL_ITEM_FIELD_ALIASES: Record<PiItemFieldKey, readonly string[]> = {
  sortNo: ['sortNo', 'lineNo', 'sequenceNo', '序号', '行号'],
  itemName: [
    'itemName',
    'productName',
    'description',
    'ITEM NAME',
    '品名',
    '产品名称',
    '货物名称',
  ],
  specification: ['specification', 'spec', 'SPECIFICATION', '规格', '产品规格'],
  quantity: ['quantity', 'qty', 'QUANTITY', '数量', '实际生产数量'],
  unit: ['unit', 'UNIT', '单位', '件数'],
  unitPrice: ['unitPrice', 'price', 'UNIT PRICE', '单价', '净重'],
  subtotal: [
    'subtotal',
    'lineTotal',
    'SUB TOTAL',
    'SUBTOTAL形式发票',
    '小计',
    '金额小计',
    '实际发票',
    '毛重',
  ],
}

const SELECTION_POLL_INTERVAL_MS = 1000
const TABLE_SWITCH_POLL_INTERVAL_MS = 100
const TABLE_SWITCH_TIMEOUT_MS = 5000

export async function loadPiSnapshot(
  template: PrintTemplate = DEFAULT_TEST_TEMPLATE,
  recordIds?: string[],
): Promise<PiSnapshot> {
  const tableContext = await resolveTableContext(template)
  const issues: ValidationIssue[] = []
  const documentLabel = DOCUMENT_KIND_LABELS[template.documentKind] ?? '单据'

  if (tableContext.mainTableName !== template.mainTableName) {
    issues.push({
      severity: 'blocker',
      code: 'wrong-table',
      message: `当前表「${tableContext.mainTableName}」不是这个模板的数据源。点击上方“切换到 ${template.mainTableName} 并选择记录”，插件会自动切换；当前表里已经勾选的记录不会带入。`,
    })
    return buildSnapshot(tableContext, template, [], issues, [])
  }

  const scopedRecordIds = recordIds ?? (await getSelectedRecordIds(tableContext.view))
  if (scopedRecordIds.length > MAX_PI_DOCUMENTS_PER_BATCH) {
    issues.push({
      severity: 'blocker',
      code: 'batch-too-large',
      message: `一次最多生成 ${MAX_PI_DOCUMENTS_PER_BATCH} 条${documentLabel}，请分批选择记录。`,
    })
    return buildSnapshot(tableContext, template, [], issues, scopedRecordIds)
  }

  if (!scopedRecordIds.length) {
    issues.push({
      severity: 'blocker',
      code: 'no-records',
      message: `请先在飞书表格每行最左侧勾选要打印的${documentLabel}记录，或点击“选择要打印的记录”。`,
    })
    return buildSnapshot(tableContext, template, [], issues, [])
  }

  const documents = await loadPiDocuments(tableContext, template, scopedRecordIds, issues)
  return buildSnapshot(tableContext, template, documents, issues, scopedRecordIds)
}

export async function pickPiRecordIds(
  snapshot: PiSnapshot,
  requiredTableName?: string,
): Promise<string[]> {
  if (snapshot.context.source === 'mock') {
    return snapshot.selectedRecordIds
  }

  const wrongTableIssue = snapshot.issues.find((issue) => issue.code === 'wrong-table')
  let tableId = snapshot.context.mainTableId
  let viewId = snapshot.context.viewId

  if (wrongTableIssue) {
    const targetTableName = requiredTableName?.trim()
    const tableMetas = await bitable.base.getTableMetaList()
    const targetTableMeta = tableMetas.find((tableMeta) => tableMeta.name === targetTableName)
    if (!targetTableMeta) {
      throw new Error(`找不到模板需要的数据表「${targetTableName || '未设置'}」，请检查模板数据源。`)
    }

    const switched = await ui.switchToTable(targetTableMeta.id)
    if (!switched) {
      throw new Error(`未能切换到数据表「${targetTableMeta.name}」，请在左侧手动打开后重试。`)
    }

    const targetTable = await waitForActiveTable(targetTableMeta.id)
    const targetView = await targetTable.getActiveView()
    const targetViewMeta = await targetView.getMeta()
    tableId = targetTableMeta.id
    viewId = targetViewMeta.id
  }

  const recordIds = await ui.selectRecordIdList(tableId, viewId)
  if (recordIds.length > MAX_PI_DOCUMENTS_PER_BATCH) {
    throw new Error(`一次最多选择 ${MAX_PI_DOCUMENTS_PER_BATCH} 条单据，请分批选择。`)
  }

  return recordIds
}

async function waitForActiveTable(targetTableId: string): Promise<ITable> {
  const startedAt = Date.now()

  while (Date.now() - startedAt < TABLE_SWITCH_TIMEOUT_MS) {
    const activeTable = await bitable.base.getActiveTable()
    const activeTableMeta = await activeTable.getMeta()
    if (activeTableMeta.id === targetTableId) {
      return activeTable
    }
    await new Promise((resolve) => window.setTimeout(resolve, TABLE_SWITCH_POLL_INTERVAL_MS))
  }

  throw new Error('数据表切换超时，请稍后重试。')
}

export async function notifyHost(message: string): Promise<void> {
  try {
    await ui.showToast({ message })
  } catch {
    // Outside the Feishu host this is a no-op.
  }
}

export async function loadDataSourceSchema(
  preferredTableNames: string[] = [],
): Promise<DataSourceSchema> {
  try {
    const [tableMetas, activeTable] = await Promise.all([
      bitable.base.getTableMetaList(),
      bitable.base.getActiveTable(),
    ])
    const activeTableMeta = await activeTable.getMeta()
    const hydratedFields = new Map<string, DataSourceSchema['tables'][number]['fields']>()

    const hydrateTableFields = async (tableId: string) => {
      if (hydratedFields.has(tableId)) {
        return hydratedFields.get(tableId) ?? []
      }

      const table = tableId === activeTableMeta.id
        ? activeTable
        : await bitable.base.getTableById(tableId)
      const fields = (await table.getFieldMetaList()).map((field) => ({
        id: field.id,
        name: field.name,
        type: String(field.type),
        linkedTableId:
          field.property &&
          typeof field.property === 'object' &&
          'tableId' in field.property &&
          typeof field.property.tableId === 'string'
            ? field.property.tableId
            : undefined,
      }))
      hydratedFields.set(tableId, fields)
      return fields
    }

    // Large production Bases can contain dozens of tables. Hydrating every field list
    // before showing the plugin made schema discovery exceed the host timeout. Hydrate
    // the current table plus the tables required by the active template, then hydrate
    // every table linked from those roots. This keeps startup bounded while still
    // supporting a template whose main table differs from the table that was active
    // when the plugin first opened.
    await hydrateTableFields(activeTableMeta.id)
    const preferredTableNameSet = new Set(
      preferredTableNames.map((name) => name.trim()).filter(Boolean),
    )
    const preferredTableIds = tableMetas
      .filter((tableMeta) => preferredTableNameSet.has(tableMeta.name))
      .map((tableMeta) => tableMeta.id)
    await Promise.all(preferredTableIds.map((tableId) => hydrateTableFields(tableId)))

    const linkedTableIds = new Set(
      [...hydratedFields.values()]
        .flat()
        .map((field) => field.linkedTableId)
        .filter((tableId): tableId is string => Boolean(tableId)),
    )
    await Promise.all(
      [...linkedTableIds]
        .filter((tableId) => tableMetas.some((tableMeta) => tableMeta.id === tableId))
        .map((tableId) => hydrateTableFields(tableId)),
    )

    const tables = tableMetas.map((tableMeta) => ({
      id: tableMeta.id,
      name: tableMeta.name,
      fields: hydratedFields.get(tableMeta.id) ?? [],
    }))

    return {
      source: 'feishu',
      activeTableName: activeTableMeta.name,
      tables,
    }
  } catch {
    return getMockDataSourceSchema()
  }
}

const LINK_FIELD_TYPES = new Set(['18', '21'])

export type OfficialDataSourceMatch = {
  mainTableName: string
  itemTableName: string
  linkedItemsFieldName: string
  matchedFieldCount: number
  totalFieldCount: number
}

/**
 * The original Feishu print plugin never stores a table name in its exported
 * templates. A template is bound to whichever table contains the referenced
 * fields, and the item rows come from the link field named in the dynamic row
 * `rootPath`. Reproduce that: find the table that owns the link field and most of
 * the referenced main fields, preferring the table id cached in the export, then
 * the active table. Returns the schema extended with the matched tables' fields.
 */
export async function locateOfficialDataSource(
  template: PrintTemplate,
  schema: DataSourceSchema | null,
): Promise<{ schema: DataSourceSchema | null; match: OfficialDataSourceMatch | null }> {
  const official = template.officialTemplate
  if (!official || !schema || schema.source !== 'feishu') {
    return { schema, match: null }
  }

  const linkFieldName = official.dynamicRoots[0] ?? ''
  const mainFieldNames = official.mainFieldRefs.filter((ref) => ref && !ref.includes('/'))
  const cachedTableIds = readCachedTableIds(official.content)
  const fieldCache = new Map(
    schema.tables.filter((table) => table.fields.length).map((table) => [table.id, table.fields]),
  )

  const loadFields = async (tableId: string) => {
    const cached = fieldCache.get(tableId)
    if (cached) return cached
    try {
      const table = await bitable.base.getTableById(tableId)
      const fields = (await table.getFieldMetaList()).map((field) => ({
        id: field.id,
        name: field.name,
        type: String(field.type),
        linkedTableId:
          field.property &&
          typeof field.property === 'object' &&
          'tableId' in field.property &&
          typeof field.property.tableId === 'string'
            ? field.property.tableId
            : undefined,
      }))
      fieldCache.set(tableId, fields)
      return fields
    } catch {
      fieldCache.set(tableId, [])
      return []
    }
  }

  const tableById = new Map(schema.tables.map((table) => [table.id, table]))
  const activeTableId = schema.tables.find((table) => table.name === schema.activeTableName)?.id
  const orderedIds = [
    ...cachedTableIds.filter((id) => tableById.has(id)),
    ...(activeTableId ? [activeTableId] : []),
    ...schema.tables.map((table) => table.id),
  ].filter((id, index, list) => list.indexOf(id) === index)

  type Candidate = { tableId: string; itemTableId: string; score: number; order: number }
  let best: Candidate | null = null
  const consider = async (tableId: string, order: number) => {
    const fields = await loadFields(tableId)
    const fieldNames = new Set(fields.map((field) => field.name))
    const linkField = linkFieldName
      ? fields.find(
          (field) =>
            field.name === linkFieldName &&
            LINK_FIELD_TYPES.has(field.type) &&
            field.linkedTableId &&
            tableById.has(field.linkedTableId),
        )
      : undefined
    if (linkFieldName && !linkField) return
    const score = mainFieldNames.filter((name) => fieldNames.has(name)).length
    if (!linkFieldName && score === 0) return
    if (!best || score > best.score || (score === best.score && order < best.order)) {
      best = { tableId, itemTableId: linkField?.linkedTableId ?? tableId, score, order }
    }
  }

  // Fast path: the cached / active tables usually match completely.
  const fastIds = orderedIds.slice(0, cachedTableIds.length + 1)
  for (const [order, tableId] of fastIds.entries()) {
    await consider(tableId, order)
  }
  const fastBest = best as Candidate | null
  if (!fastBest || fastBest.score < mainFieldNames.length) {
    const rest = orderedIds.slice(fastIds.length)
    for (let index = 0; index < rest.length; index += 6) {
      await Promise.all(
        rest.slice(index, index + 6).map((tableId, offset) => consider(tableId, fastIds.length + index + offset)),
      )
    }
  }

  const winner = best as Candidate | null
  if (!winner) {
    return { schema: withFields(schema, fieldCache), match: null }
  }
  await loadFields(winner.itemTableId)
  return {
    schema: withFields(schema, fieldCache),
    match: {
      mainTableName: tableById.get(winner.tableId)?.name ?? '',
      itemTableName: tableById.get(winner.itemTableId)?.name ?? '',
      linkedItemsFieldName: linkFieldName,
      matchedFieldCount: winner.score,
      totalFieldCount: mainFieldNames.length,
    },
  }
}

function withFields(
  schema: DataSourceSchema,
  fieldCache: Map<string, DataSourceSchema['tables'][number]['fields']>,
): DataSourceSchema {
  return {
    ...schema,
    tables: schema.tables.map((table) => ({
      ...table,
      fields: table.fields.length ? table.fields : fieldCache.get(table.id) ?? [],
    })),
  }
}

function readCachedTableIds(content: Record<string, unknown>): string[] {
  const ids: string[] = []
  const meta = content.baseFieldMetaCache as { tables?: Record<string, unknown> } | undefined
  if (meta?.tables && typeof meta.tables === 'object') {
    ids.push(...Object.keys(meta.tables))
  }
  return ids.filter((id) => /^tbl[0-9A-Za-z]+$/.test(id))
}

export async function loadSyncedTemplate(): Promise<PrintTemplate | null> {
  return null
}

export function getMockDataSourceSchema(): DataSourceSchema {
  return {
    source: 'mock',
    activeTableName: PI_MAIN_TABLE_NAME,
    tables: [
      {
        id: 'tbl_mock_pi_export',
        name: PI_MAIN_TABLE_NAME,
        fields: [
          ...Object.values(MAIN_FIELD_LABELS),
          LINKED_ITEMS_FIELD_NAME,
        ].map((name) => ({
          id: `mock-${name}`,
          name,
          type: 'mock',
          linkedTableId: name === LINKED_ITEMS_FIELD_NAME ? 'tbl_mock_pi_items' : undefined,
        })),
      },
      {
        id: 'tbl_mock_pi_items',
        name: PI_ITEM_TABLE_NAME,
        fields: Object.values(ITEM_FIELD_LABELS).map((name) => ({
          id: `mock-${name}`,
          name,
          type: 'mock',
        })),
      },
    ],
  }
}

export function subscribeSelectionChange(onChange: () => void): () => void {
  let isDisposed = false
  let isPolling = false
  let lastCheckedRecordFingerprint: string | null = null
  let unsubscribeHost = () => {}

  try {
    unsubscribeHost = bitable.base.onSelectionChange(() => {
      // The host event already schedules a refresh. Let the next poll establish a new
      // baseline so that the same interaction does not trigger a second refresh.
      lastCheckedRecordFingerprint = null
      onChange()
    })
  } catch {
    // Older Feishu hosts may not expose the event. Keep the polling fallback active.
  }

  const pollCheckedRecords = async () => {
    if (isDisposed || isPolling) {
      return
    }

    isPolling = true
    try {
      const fingerprint = await getCheckedRecordFingerprint()
      if (lastCheckedRecordFingerprint === null) {
        lastCheckedRecordFingerprint = fingerprint
      } else if (fingerprint !== lastCheckedRecordFingerprint) {
        lastCheckedRecordFingerprint = fingerprint
        onChange()
      }
    } catch {
      // The Base can be switching tables or views while a poll is in flight.
    } finally {
      isPolling = false
    }
  }

  void pollCheckedRecords()
  const pollTimer = window.setInterval(() => {
    void pollCheckedRecords()
  }, SELECTION_POLL_INTERVAL_MS)

  return () => {
    isDisposed = true
    window.clearInterval(pollTimer)
    unsubscribeHost()
  }
}

async function getCheckedRecordFingerprint(): Promise<string> {
  const table = await bitable.base.getActiveTable()
  const view = await resolveActiveView(table)
  const [tableMeta, viewMeta] = await Promise.all([table.getMeta(), view.getMeta()])
  let recordIds: string[]

  if (viewCheckers.isGridView(view)) {
    recordIds = await view.getSelectedRecordIdList()
  } else {
    const selection = await bitable.base.getSelection()
    recordIds = selection.recordId ? [selection.recordId] : []
  }

  return `${tableMeta.id}:${viewMeta.id}:${[...recordIds].sort().join(',')}`
}

async function resolveTableContext(template: PrintTemplate): Promise<TableContext> {
  const mainTable = await bitable.base.getActiveTable()
  const view = await resolveActiveView(mainTable)
  const mainTableMeta = await mainTable.getMeta()
  const viewMeta = await view.getMeta()
  const itemTable = await bitable.base.getTableByName(template.itemTableName || PI_ITEM_TABLE_NAME)
  const itemTableMeta = await itemTable.getMeta()

  return {
    mainTable,
    itemTable,
    view,
    mainTableId: mainTableMeta.id,
    mainTableName: mainTableMeta.name,
    itemTableId: itemTableMeta.id,
    itemTableName: itemTableMeta.name,
    viewId: viewMeta.id,
    viewName: viewMeta.name,
  }
}

async function resolveActiveView(table: ITable): Promise<IView> {
  const selection = await bitable.base.getSelection()
  return selection.viewId ? table.getViewById(selection.viewId) : table.getActiveView()
}

async function getSelectedRecordIds(view: IView): Promise<string[]> {
  if (viewCheckers.isGridView(view)) {
    const selected = await view.getSelectedRecordIdList()
    if (selected.length) {
      return selected
    }
  }

  const selection = await bitable.base.getSelection()
  return selection.recordId ? [selection.recordId] : []
}

async function loadPiDocuments(
  tableContext: TableContext,
  template: PrintTemplate,
  recordIds: string[],
  issues: ValidationIssue[],
): Promise<PiPrintDocument[]> {
  if (template.officialTemplate) {
    return loadOfficialDocuments(tableContext, template, recordIds, issues)
  }

  const mainFieldIds = await resolveFieldIds<PiMainFieldKey>(
    tableContext.mainTable,
    buildMainFieldLabels(template),
    issues,
    'main-field-missing',
  )
  const itemFieldIds = await resolveFieldIds<PiItemFieldKey>(
    tableContext.itemTable,
    buildItemFieldLabels(template),
    issues,
    'item-field-missing',
  )
  const linkedItemsFieldId = await resolveSingleFieldId(
    tableContext.mainTable,
    template.linkedItemsFieldName || LINKED_ITEMS_FIELD_NAME,
    issues,
    'linked-items-field-missing',
  )

  const hasBlockingSchemaIssue = issues.some((issue) => issue.severity === 'blocker')
  if (hasBlockingSchemaIssue) {
    return []
  }

  const documents = await Promise.all(
    recordIds.map(async (recordId) => {
      const fields = await loadMainFields(tableContext.mainTable, recordId, mainFieldIds)
      const linkedValue = await tableContext.mainTable.getCellValue(linkedItemsFieldId, recordId)
      const linkedRecordIds = extractLinkedRecordIds(linkedValue)
      const items = await loadItems(tableContext.itemTable, linkedRecordIds, itemFieldIds)
      const sortedItems = sortItems(items)

      addDocumentIssues(recordId, template, fields, sortedItems, issues)

      return {
        recordId,
        title: fields.invoiceNo || recordId,
        fields,
        items: sortedItems,
      }
    }),
  )

  return documents
}

async function loadOfficialDocuments(
  tableContext: TableContext,
  template: PrintTemplate,
  recordIds: string[],
  issues: ValidationIssue[],
): Promise<PiPrintDocument[]> {
  const mainFieldIds = await resolveFieldIds<string>(
    tableContext.mainTable,
    buildTemplateFieldLabels(template.mainFields),
    issues,
    'official-main-field-missing',
  )
  const itemFieldIds = await resolveFieldIds<string>(
    tableContext.itemTable,
    buildTemplateFieldLabels(template.itemFields),
    issues,
    'official-item-field-missing',
  )
  const dynamicRoot = template.officialTemplate?.dynamicRoots[0] || template.linkedItemsFieldName
  const linkedItemsFieldId = await resolveSingleFieldId(
    tableContext.mainTable,
    template.linkedItemsFieldName || dynamicRoot,
    issues,
    'linked-items-field-missing',
  )

  const hasBlockingSchemaIssue = issues.some((issue) => issue.severity === 'blocker')
  if (hasBlockingSchemaIssue) {
    return []
  }

  const ownerFieldId = await findOwnerFieldId(tableContext.mainTable)

  const documents = await Promise.all(
    recordIds.map(async (recordId) => {
      const ownerName = ownerFieldId
        ? await safeGetCellString(tableContext.mainTable, ownerFieldId, recordId)
        : ''
      const officialFields = await loadOfficialFieldValues(
        tableContext.mainTable,
        recordId,
        mainFieldIds,
      )
      const linkedValue = await tableContext.mainTable.getCellValue(linkedItemsFieldId, recordId)
      const linkedRecordIds = extractLinkedRecordIds(linkedValue)
      const itemRows = await loadOfficialItemRows(
        tableContext.itemTable,
        linkedRecordIds,
        itemFieldIds,
        dynamicRoot,
      )
      const official: OfficialPrintDocumentData = {
        fields: officialFields,
        itemGroups: {
          [dynamicRoot]: itemRows,
        },
      }
      const fields = buildCanonicalMainFields(officialFields, template.mainFields)
      const items = sortItems(
        buildCanonicalItems(itemRows, linkedRecordIds, recordId, template.itemFields),
      )
      // 整行都是空的（没有任何字段内容、也没有明细）：多半是误勾选的空白行，打印会多出一页空白，直接跳过。
      if (!linkedRecordIds.length && isBlankOfficialData(official)) {
        return null
      }

      const title = fields.invoiceNo || recordId
      fields.invoiceNo ||= title

      addOfficialDocumentIssues(recordId, template, official, issues)

      return {
        recordId,
        title,
        fields,
        items,
        official,
        ownerName,
      }
    }),
  )

  const kept = documents.filter((document): document is NonNullable<typeof document> => document !== null)
  const skipped = documents.length - kept.length
  if (skipped > 0) {
    issues.push({
      severity: kept.length ? 'warning' : 'blocker',
      code: 'blank-records-skipped',
      message: kept.length
        ? `勾选的记录里有 ${skipped} 条是空白行（所有字段都没填），已自动跳过，不会打印出空白页。`
        : '勾选的记录都是空白行（所有字段都没填），请勾选有内容的记录。',
    })
  }
  return kept
}

function isBlankOfficialData(official: OfficialPrintDocumentData): boolean {
  const hasContent = (value: OfficialPrintValue | undefined) =>
    Boolean(value && (value.text.trim() || value.imageUrls?.length))
  return (
    !Object.values(official.fields).some(hasContent) &&
    !Object.values(official.itemGroups).some((rows) => rows.some((row) => Object.values(row).some(hasContent)))
  )
}

function buildCanonicalMainFields(
  officialFields: Record<string, OfficialPrintValue>,
  mappings: PrintTemplate['mainFields'],
): PiPrintFields {
  const fields: PiPrintFields = { ...EMPTY_MAIN_FIELDS }

  ;(Object.keys(OFFICIAL_MAIN_FIELD_ALIASES) as PiMainFieldKey[]).forEach((key) => {
    fields[key] = readOfficialAliasText(
      officialFields,
      expandOfficialAliases(OFFICIAL_MAIN_FIELD_ALIASES[key], mappings),
    )
  })

  return fields
}

function buildCanonicalItems(
  itemRows: Record<string, OfficialPrintValue>[],
  linkedRecordIds: string[],
  documentRecordId: string,
  mappings: PrintTemplate['itemFields'],
): PiPrintItem[] {
  return itemRows.map((row, index) => {
    const item = {
      recordId: linkedRecordIds[index] || `${documentRecordId}-item-${index + 1}`,
      sortNo: '',
      itemName: '',
      specification: '',
      quantity: '',
      unit: '',
      unitPrice: '',
      subtotal: '',
    } satisfies PiPrintItem

    ;(Object.keys(OFFICIAL_ITEM_FIELD_ALIASES) as PiItemFieldKey[]).forEach((key) => {
      item[key] = readOfficialAliasText(
        row,
        expandOfficialAliases(OFFICIAL_ITEM_FIELD_ALIASES[key], mappings),
      )
    })

    return item
  })
}

function expandOfficialAliases(
  aliases: readonly string[],
  mappings: PrintTemplate['mainFields'],
): string[] {
  const expanded = new Set(aliases)
  const normalizedAliases = new Set(aliases.map(normalizeOfficialAlias))

  mappings.forEach((mapping) => {
    const mappingAliases = [mapping.key, getOfficialLeafFieldName(mapping.key), mapping.label]
    if (mappingAliases.some((alias) => normalizedAliases.has(normalizeOfficialAlias(alias)))) {
      mappingAliases.forEach((alias) => expanded.add(alias))
    }
  })

  return Array.from(expanded)
}

function readOfficialAliasText(
  values: Record<string, OfficialPrintValue>,
  aliases: readonly string[],
): string {
  for (const alias of aliases) {
    const text = values[alias]?.text.trim()
    if (text) {
      return text
    }
  }

  const normalizedValues = new Map<string, string>()
  Object.entries(values).forEach(([key, value]) => {
    const text = value.text.trim()
    if (text && !normalizedValues.has(normalizeOfficialAlias(key))) {
      normalizedValues.set(normalizeOfficialAlias(key), text)
    }
  })

  for (const alias of aliases) {
    const text = normalizedValues.get(normalizeOfficialAlias(alias))
    if (text) {
      return text
    }
  }

  return ''
}

function normalizeOfficialAlias(value: string): string {
  return getOfficialLeafFieldName(normalizeOfficialFieldPath(value))
    .toLocaleLowerCase()
    .replace(/[\s_.\-:：/\\()[\]{}]+/g, '')
}

function buildMainFieldLabels(template: PrintTemplate): Record<PiMainFieldKey, string> {
  return {
    ...MAIN_FIELD_LABELS,
    ...Object.fromEntries(
      template.mainFields
        .filter((field): field is { key: PiMainFieldKey; label: string; required: boolean } =>
          field.key in MAIN_FIELD_LABELS,
        )
        .map((field) => [field.key, field.label]),
    ),
  }
}

function buildItemFieldLabels(template: PrintTemplate): Record<PiItemFieldKey, string> {
  return {
    ...ITEM_FIELD_LABELS,
    ...Object.fromEntries(
      template.itemFields
        .filter((field): field is { key: PiItemFieldKey; label: string; required: boolean } =>
          field.key in ITEM_FIELD_LABELS,
        )
        .map((field) => [field.key, field.label]),
    ),
  }
}

function buildTemplateFieldLabels(fields: PrintTemplate['mainFields']): Record<string, string> {
  return Object.fromEntries(fields.map((field) => [field.key, field.label]))
}

async function resolveFieldIds<T extends string>(
  table: ITable,
  labels: Record<T, string>,
  issues: ValidationIssue[],
  missingCode: string,
): Promise<FieldIdMap<T>> {
  const metaList = await table.getFieldMetaList()
  const map = Object.fromEntries(
    (Object.keys(labels) as T[]).map((key) => {
      const field = findFieldByName(metaList, labels[key])
      if (!field) {
        issues.push({
          severity: 'blocker',
          code: missingCode,
          message: `缺少字段「${labels[key]}」。`,
        })
      }

      return [key, field?.id ?? null]
    }),
  ) as FieldIdMap<T>

  return map
}

async function resolveSingleFieldId(
  table: ITable,
  name: string,
  issues: ValidationIssue[],
  missingCode: string,
): Promise<string> {
  const metaList = await table.getFieldMetaList()
  const field = findFieldByName(metaList, name)
  if (!field) {
    issues.push({
      severity: 'blocker',
      code: missingCode,
      message: `缺少关联字段「${name}」。`,
    })
  }

  return field?.id ?? ''
}

function findFieldByName(fields: IFieldMeta[], name: string): IFieldMeta | undefined {
  return fields.find((field) => field.name.trim() === name)
}

async function loadMainFields(
  table: ITable,
  recordId: string,
  fieldIds: FieldIdMap<PiMainFieldKey>,
): Promise<PiPrintFields> {
  const fields: PiPrintFields = { ...EMPTY_MAIN_FIELDS }

  await Promise.all(
    (Object.keys(fieldIds) as PiMainFieldKey[]).map(async (key) => {
      const fieldId = fieldIds[key]
      fields[key] = fieldId ? await safeGetCellString(table, fieldId, recordId) : ''
    }),
  )

  return fields
}

async function loadItems(
  table: ITable,
  recordIds: string[],
  fieldIds: FieldIdMap<PiItemFieldKey>,
): Promise<PiPrintItem[]> {
  return Promise.all(
    recordIds.map(async (recordId) => {
      const item = {
        recordId,
        sortNo: '',
        itemName: '',
        specification: '',
        quantity: '',
        unit: '',
        unitPrice: '',
        subtotal: '',
      } satisfies PiPrintItem

      await Promise.all(
        (Object.keys(fieldIds) as PiItemFieldKey[]).map(async (key) => {
          const fieldId = fieldIds[key]
          item[key] = fieldId ? await safeGetCellString(table, fieldId, recordId) : ''
        }),
      )

      return item
    }),
  )
}

// 打印人员：读取记录的“负责人”（找不到该字段时不影响打印）。
const OWNER_FIELD_NAMES = ['负责人', '业务员', '跟单员']

async function findOwnerFieldId(table: ITable): Promise<string> {
  try {
    const metas = await table.getFieldMetaList()
    for (const name of OWNER_FIELD_NAMES) {
      const meta = metas.find((item) => item.name.trim() === name)
      if (meta) return meta.id
    }
  } catch {
    // ignore
  }
  return ''
}

function cellValueToText(value: unknown): string {
  const parts: string[] = []
  const visit = (item: unknown, depth: number) => {
    if (item === null || item === undefined || depth > 4) return
    if (typeof item === 'string') {
      if (item.trim()) parts.push(item)
      return
    }
    if (typeof item === 'number' || typeof item === 'boolean') {
      parts.push(String(item))
      return
    }
    if (Array.isArray(item)) {
      // 富文本片段（[{type:'text', text:'…'}, …]）直接拼接，其他多值用逗号分隔。
      const isSegments = item.every(
        (segment) => segment && typeof segment === 'object' && 'text' in (segment as Record<string, unknown>),
      )
      if (isSegments) {
        const joined = item.map((segment) => String((segment as Record<string, unknown>).text ?? '')).join('')
        if (joined.trim()) parts.push(joined)
        return
      }
      item.forEach((child) => visit(child, depth + 1))
      return
    }
    if (typeof item === 'object') {
      const record = item as Record<string, unknown>
      // 附件不当文字。
      if ('token' in record && ('size' in record || 'type' in record) && 'name' in record) return
      for (const key of ['text', 'name', 'value', 'value_extra']) {
        if (key in record) {
          visit(record[key], depth + 1)
          return
        }
      }
    }
  }
  visit(value, 0)
  return parts.join(', ').trim()
}

async function safeGetCellString(table: ITable, fieldId: string, recordId: string): Promise<string> {
  try {
    const value = await table.getCellString(fieldId, recordId)
    return value.trim()
  } catch {
    return ''
  }
}

async function safeGetOfficialValue(
  table: ITable,
  fieldId: string,
  recordId: string,
): Promise<OfficialPrintValue> {
  const [cellText, rawValue] = await Promise.all([
    safeGetCellString(table, fieldId, recordId),
    safeGetCellValue(table, fieldId, recordId),
  ])
  // “查找引用”等字段偶尔读不到显示文字（飞书还在计算时会返回空），这时从原始值里取文字。
  const text = cellText || cellValueToText(rawValue)

  const imageAttachments = extractImageAttachments(rawValue)
  const attachmentResult = imageAttachments.length
    ? await safeGetCellAttachmentImages(table, imageAttachments, fieldId, recordId)
    : { imageSources: [], failed: false }

  return {
    text,
    imageUrls: [...extractImageUrls(rawValue), ...attachmentResult.imageSources],
    imageLoadFailed: attachmentResult.failed,
  }
}

async function safeGetCellAttachmentImages(
  table: ITable,
  attachments: ImageAttachmentRef[],
  fieldId: string,
  recordId: string,
): Promise<{ imageSources: string[]; failed: boolean }> {
  const tokens = attachments.map((attachment) => attachment.token)

  try {
    const thumbnails = await table.getCellThumbnailUrls(
      tokens,
      fieldId,
      recordId,
      ImageQuality.MAX,
    )
    const imageSources = thumbnails.flatMap((thumbnail, index) => {
      const source = normalizeAttachmentImageSource(thumbnail, attachments[index]?.mimeType)
      return source ? [source] : []
    })
    if (imageSources.length === attachments.length) {
      return { imageSources, failed: false }
    }
  } catch {
    // Fall back to the temporary original-file URLs below.
  }

  try {
    const urls = await table.getCellAttachmentUrls(tokens, fieldId, recordId)
    const imageSources = urls.filter(
      (url): url is string => typeof url === 'string' && /^https?:\/\//i.test(url),
    )
    return {
      imageSources,
      failed: imageSources.length !== attachments.length,
    }
  } catch {
    return { imageSources: [], failed: true }
  }
}

function normalizeAttachmentImageSource(source: unknown, mimeType?: string): string | null {
  if (typeof source !== 'string') {
    return null
  }

  const trimmed = source.trim()
  if (/^(?:data:image\/|https?:\/\/)/i.test(trimmed)) {
    return trimmed
  }

  const compactBase64 = trimmed.replace(/\s+/g, '')
  if (compactBase64.length < 64 || !/^[a-z\d+/]+={0,2}$/i.test(compactBase64)) {
    return null
  }

  const safeMimeType =
    inferBase64ImageMimeType(compactBase64) ||
    (mimeType?.startsWith('image/') ? mimeType : 'image/jpeg')
  return `data:${safeMimeType};base64,${compactBase64}`
}

function inferBase64ImageMimeType(base64: string): string | null {
  if (base64.startsWith('/9j/')) {
    return 'image/jpeg'
  }
  if (base64.startsWith('iVBORw0KGgo')) {
    return 'image/png'
  }
  if (base64.startsWith('R0lGOD')) {
    return 'image/gif'
  }
  if (base64.startsWith('UklGR')) {
    return 'image/webp'
  }
  if (base64.startsWith('Qk')) {
    return 'image/bmp'
  }
  if (base64.startsWith('PHN2Zy') || base64.startsWith('PD94bWwg')) {
    return 'image/svg+xml'
  }
  return null
}

async function safeGetCellValue(
  table: ITable,
  fieldId: string,
  recordId: string,
): Promise<IOpenCellValue | null> {
  try {
    return await table.getCellValue(fieldId, recordId)
  } catch {
    return null
  }
}

async function loadOfficialFieldValues(
  table: ITable,
  recordId: string,
  fieldIds: FieldIdMap<string>,
): Promise<Record<string, OfficialPrintValue>> {
  const values: Record<string, OfficialPrintValue> = {}

  await Promise.all(
    Object.entries(fieldIds).map(async ([fieldRef, fieldId]) => {
      const value = fieldId ? await safeGetOfficialValue(table, fieldId, recordId) : { text: '' }
      addOfficialValueAliases(values, fieldRef, value)
    }),
  )

  return values
}

async function loadOfficialItemRows(
  table: ITable,
  recordIds: string[],
  fieldIds: FieldIdMap<string>,
  dynamicRoot: string,
): Promise<Record<string, OfficialPrintValue>[]> {
  return Promise.all(
    recordIds.map(async (recordId) => {
      const row: Record<string, OfficialPrintValue> = {}

      await Promise.all(
        Object.entries(fieldIds).map(async ([fieldRef, fieldId]) => {
          const value = fieldId ? await safeGetOfficialValue(table, fieldId, recordId) : { text: '' }
          addOfficialValueAliases(row, fieldRef, value, dynamicRoot)
        }),
      )

      return row
    }),
  )
}

function addOfficialValueAliases(
  target: Record<string, OfficialPrintValue>,
  fieldRef: string,
  value: OfficialPrintValue,
  dynamicRoot?: string,
) {
  const normalized = normalizeOfficialFieldPath(fieldRef)
  const stripped = dynamicRoot ? stripOfficialRoot(normalized, dynamicRoot) : normalized
  const leaf = getOfficialLeafFieldName(normalized)
  target[normalized] = value
  target[stripped] = value
  target[leaf] = value
}

function extractLinkedRecordIds(value: IOpenCellValue): string[] {
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    return []
  }

  const link = value as { recordIds?: unknown; record_ids?: unknown }
  const recordIds = Array.isArray(link.recordIds) ? link.recordIds : link.record_ids

  return Array.isArray(recordIds) ? recordIds.filter((id): id is string => typeof id === 'string') : []
}

function extractImageUrls(value: unknown): string[] {
  const urls = new Set<string>()

  const visit = (current: unknown) => {
    if (!current) {
      return
    }

    if (typeof current === 'string') {
      if (/^https?:\/\//i.test(current)) {
        urls.add(current)
      }
      return
    }

    if (Array.isArray(current)) {
      current.forEach(visit)
      return
    }

    if (typeof current === 'object') {
      const record = current as Record<string, unknown>
      ;['url', 'src', 'previewUrl', 'preview_url', 'fileUrl', 'file_url', 'tmpUrl', 'tmp_url'].forEach(
        (key) => {
          const next = record[key]
          if (typeof next === 'string' && /^https?:\/\//i.test(next)) {
            urls.add(next)
          }
        },
      )
      Object.values(record).forEach(visit)
    }
  }

  visit(value)
  return Array.from(urls)
}

type ImageAttachmentRef = {
  token: string
  mimeType: string
}

function extractImageAttachments(value: unknown): ImageAttachmentRef[] {
  if (!Array.isArray(value)) {
    return []
  }

  return value.flatMap((item) => {
    if (!item || typeof item !== 'object') {
      return []
    }

    const attachment = item as Record<string, unknown>
    const token = typeof attachment.token === 'string' ? attachment.token : ''
    const name = typeof attachment.name === 'string' ? attachment.name : ''
    const type = typeof attachment.type === 'string' ? attachment.type.toLowerCase() : ''
    const mimeType = inferImageMimeType(type, name)

    return token && mimeType ? [{ token, mimeType }] : []
  })
}

function inferImageMimeType(type: string, name: string): string | null {
  if (type.startsWith('image/')) {
    return type
  }

  const mimeTypes: Record<string, string> = {
    avif: 'image/avif',
    bmp: 'image/bmp',
    gif: 'image/gif',
    jpeg: 'image/jpeg',
    jpg: 'image/jpeg',
    png: 'image/png',
    svg: 'image/svg+xml',
    'svg+xml': 'image/svg+xml',
    webp: 'image/webp',
  }
  const typeExtension = type.replace(/^\./, '')
  const nameExtension = name.match(/\.([a-z\d+]+)$/i)?.[1]?.toLowerCase() || ''
  return mimeTypes[typeExtension] ?? mimeTypes[nameExtension] ?? null
}

function sortItems(items: PiPrintItem[]): PiPrintItem[] {
  return [...items].sort((left, right) => {
    const leftSort = parseSortNo(left.sortNo)
    const rightSort = parseSortNo(right.sortNo)

    if (leftSort === null && rightSort === null) {
      return 0
    }

    if (leftSort === null) {
      return 1
    }

    if (rightSort === null) {
      return -1
    }

    return leftSort - rightSort
  })
}

function parseSortNo(value: string): number | null {
  const numeric = Number.parseFloat(value.replace(/[^\d.-]/g, ''))
  return Number.isFinite(numeric) ? numeric : null
}

function addDocumentIssues(
  recordId: string,
  template: PrintTemplate,
  fields: PiPrintFields,
  items: PiPrintItem[],
  issues: ValidationIssue[],
) {
  const documentLabel = DOCUMENT_KIND_LABELS[template.documentKind] ?? '单据'
  const mainFieldLabels = buildMainFieldLabels(template)

  if (!items.length) {
    issues.push({
      severity: 'blocker',
      code: 'no-items',
      message: `这条${documentLabel}没有关联的订单明细，不能生成。`,
      recordId,
    })
  }

  if (!fields.totalWithCurrency) {
    const totalFieldKind = template.documentKind === 'packing-list' ? '汇总字段' : '金额字段'
    issues.push({
      severity: 'blocker',
      code: 'missing-total',
      message: `${totalFieldKind}「${mainFieldLabels.totalWithCurrency}」为空，不能生成${documentLabel}。`,
      recordId,
    })
  }

  if (!fields.sayAmount) {
    issues.push({
      severity: 'warning',
      code: 'missing-say',
      message: `金额大写字段「${mainFieldLabels.sayAmount}」为空，生成前建议补齐。`,
      recordId,
    })
  }

  if (!fields.customerInvoiceTitle) {
    issues.push({
      severity: 'warning',
      code: 'missing-customer-title',
      message: '客户发票抬头为空，PDF 中客户信息会留空。',
      recordId,
    })
  }
}

function addOfficialDocumentIssues(
  recordId: string,
  template: PrintTemplate,
  official: OfficialPrintDocumentData,
  issues: ValidationIssue[],
) {
  template.mainFields
    .filter((field) => field.required)
    .forEach((field) => {
      if (!official.fields[field.key]?.text) {
        issues.push({
          severity: 'blocker',
          code: 'official-main-field-empty',
          message: `模板字段「${field.label}」为空。`,
          recordId,
        })
      }
    })

  const dynamicRoot = template.officialTemplate?.dynamicRoots[0] || template.linkedItemsFieldName
  if (dynamicRoot && !(official.itemGroups[dynamicRoot]?.length)) {
    issues.push({
      severity: 'blocker',
      code: 'official-no-items',
      message: `模板动态明细「${dynamicRoot}」没有关联记录。`,
      recordId,
    })
  }

  const hasImageLoadFailure = [
    ...Object.values(official.fields),
    ...Object.values(official.itemGroups).flatMap((rows) => rows.flatMap(Object.values)),
  ].some((value) => value.imageLoadFailed)

  if (hasImageLoadFailure) {
    issues.push({
      severity: 'warning',
      code: 'official-attachment-image-unavailable',
      message: '有照片附件读取失败，请确认当前账号可以查看附件，然后重新读取记录。',
      recordId,
    })
  }
}

function normalizeOfficialFieldPath(path: string): string {
  return path.replaceAll('.', '/').replaceAll('//', '/').trim()
}

function stripOfficialRoot(path: string, root: string): string {
  return path.startsWith(`${root}/`) ? path.slice(root.length + 1) : path
}

function getOfficialLeafFieldName(path: string): string {
  return path.split('/').filter(Boolean).at(-1) || path
}

function buildSnapshot(
  tableContext: TableContext,
  template: PrintTemplate,
  documents: PiPrintDocument[],
  issues: ValidationIssue[],
  selectedRecordIds: string[],
): PiSnapshot {
  const payload: PiPrintPayload = {
    templateId: template.rendererTemplateId || template.id,
    templateName: template.name,
    generatedAt: new Date().toISOString(),
    source: {
      baseName: EXPECTED_BASE_NAME,
      tableName: tableContext.mainTableName,
      viewName: tableContext.viewName,
    },
    documents,
  }

  return {
    context: {
      source: 'feishu',
      baseName: EXPECTED_BASE_NAME,
      mainTableId: tableContext.mainTableId,
      mainTableName: tableContext.mainTableName,
      itemTableId: tableContext.itemTableId,
      itemTableName: tableContext.itemTableName,
      viewId: tableContext.viewId,
      viewName: tableContext.viewName,
    },
    payload,
    issues,
    selectedRecordIds,
  }
}

const LEGACY_HOST_WORKSPACE_KEY = 'template-workspace-v2'
const HOST_WORKSPACE_MANIFEST_KEY = 'template-workspace-v3-manifest'
const HOST_WORKSPACE_CHUNK_PREFIX = 'template-workspace-v3'
const HOST_STORAGE_TIMEOUT_MS = 12_000
const HOST_STORAGE_CHUNK_SIZE = 24_000

type HostWorkspaceManifest = {
  version: 3
  bank: 'a' | 'b'
  encoding: 'gzip-base64' | 'plain'
  chunks: number
  serializedLength: number
}

let hostSaveQueue: Promise<void> = Promise.resolve()

function withHostTimeout<T>(promise: Promise<T>): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = window.setTimeout(() => reject(new Error('飞书存储响应超时。')), HOST_STORAGE_TIMEOUT_MS)
    promise.then(
      (value) => {
        window.clearTimeout(timer)
        resolve(value)
      },
      (error) => {
        window.clearTimeout(timer)
        reject(error)
      },
    )
  })
}

function isHostWorkspaceManifest(value: unknown): value is HostWorkspaceManifest {
  if (!value || typeof value !== 'object') return false
  const candidate = value as Partial<HostWorkspaceManifest>
  return (
    candidate.version === 3 &&
    (candidate.bank === 'a' || candidate.bank === 'b') &&
    (candidate.encoding === 'gzip-base64' || candidate.encoding === 'plain') &&
    Number.isInteger(candidate.chunks) &&
    Number(candidate.chunks) > 0 &&
    Number.isInteger(candidate.serializedLength) &&
    Number(candidate.serializedLength) >= 0
  )
}

function bytesToBase64(bytes: Uint8Array): string {
  const pieces: string[] = []
  const step = 0x8000
  for (let index = 0; index < bytes.length; index += step) {
    pieces.push(String.fromCharCode(...bytes.subarray(index, index + step)))
  }
  return window.btoa(pieces.join(''))
}

function base64ToBytes(value: string): Uint8Array {
  const binary = window.atob(value)
  const bytes = new Uint8Array(binary.length)
  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index)
  }
  return bytes
}

async function encodeHostWorkspace(serialized: string): Promise<{
  encoding: HostWorkspaceManifest['encoding']
  payload: string
}> {
  if (typeof CompressionStream === 'undefined') {
    return { encoding: 'plain', payload: serialized }
  }

  const stream = new Blob([serialized]).stream().pipeThrough(new CompressionStream('gzip'))
  const bytes = new Uint8Array(await new Response(stream).arrayBuffer())
  return { encoding: 'gzip-base64', payload: bytesToBase64(bytes) }
}

async function decodeHostWorkspace(
  encoding: HostWorkspaceManifest['encoding'],
  payload: string,
): Promise<string> {
  if (encoding === 'plain') return payload
  if (typeof DecompressionStream === 'undefined') {
    throw new Error('当前飞书版本不支持读取压缩模板，请升级飞书。')
  }

  const bytes = base64ToBytes(payload)
  const compressed = new ArrayBuffer(bytes.byteLength)
  new Uint8Array(compressed).set(bytes)
  const stream = new Blob([compressed]).stream().pipeThrough(new DecompressionStream('gzip'))
  return new Response(stream).text()
}

function hostWorkspaceChunkKey(bank: HostWorkspaceManifest['bank'], index: number): string {
  return `${HOST_WORKSPACE_CHUNK_PREFIX}-${bank}-${index}`
}

async function setHostValue<T>(key: string, value: T): Promise<void> {
  // 飞书偶尔响应慢：每个分片最多试 3 次，避免一次超时就整体失败。
  let lastError: unknown
  for (let attempt = 0; attempt < 3; attempt += 1) {
    try {
      const ok = await withHostTimeout(bitable.bridge.setData<T>(key, value))
      if (ok === false) throw new Error('飞书拒绝保存模板数据。')
      return
    } catch (error) {
      lastError = error
      await new Promise((resolve) => window.setTimeout(resolve, 800 * (attempt + 1)))
    }
  }
  throw lastError instanceof Error ? lastError : new Error('飞书存储响应超时。')
}

async function getHostValue(key: string): Promise<unknown> {
  // 飞书存储偶尔一个分片响应慢：每个分片最多试 3 次，避免模板整体读不出来。
  let lastError: unknown
  for (let attempt = 0; attempt < 3; attempt += 1) {
    try {
      return await withHostTimeout(bitable.bridge.getData<unknown>(key))
    } catch (error) {
      lastError = error
      await new Promise((resolve) => window.setTimeout(resolve, 800 * (attempt + 1)))
    }
  }
  throw lastError instanceof Error ? lastError : new Error('飞书存储响应超时。')
}

async function loadV3HostWorkspace(): Promise<string | null> {
  const rawManifest = await getHostValue(HOST_WORKSPACE_MANIFEST_KEY)
  if (!isHostWorkspaceManifest(rawManifest)) return null

  const chunks: string[] = []
  for (let index = 0; index < rawManifest.chunks; index += 1) {
    const value = await getHostValue(hostWorkspaceChunkKey(rawManifest.bank, index))
    if (typeof value !== 'string') throw new Error('飞书模板分片不完整。')
    chunks.push(value)
  }

  const serialized = await decodeHostWorkspace(rawManifest.encoding, chunks.join(''))
  if (serialized.length !== rawManifest.serializedLength) {
    throw new Error('飞书模板校验失败。')
  }
  return serialized
}

async function saveV3HostWorkspace(serialized: string): Promise<void> {
  const currentManifest = await withHostTimeout(
    bitable.bridge.getData<unknown>(HOST_WORKSPACE_MANIFEST_KEY),
  )
  const bank: HostWorkspaceManifest['bank'] =
    isHostWorkspaceManifest(currentManifest) && currentManifest.bank === 'a' ? 'b' : 'a'
  const encoded = await encodeHostWorkspace(serialized)
  const chunks = Array.from(
    { length: Math.ceil(encoded.payload.length / HOST_STORAGE_CHUNK_SIZE) },
    (_, index) =>
      encoded.payload.slice(index * HOST_STORAGE_CHUNK_SIZE, (index + 1) * HOST_STORAGE_CHUNK_SIZE),
  )

  for (let start = 0; start < chunks.length; start += 2) {
    await Promise.all(
      chunks.slice(start, start + 2).map((chunk, offset) =>
        setHostValue(hostWorkspaceChunkKey(bank, start + offset), chunk),
      ),
    )
  }

  await setHostValue<HostWorkspaceManifest>(HOST_WORKSPACE_MANIFEST_KEY, {
    version: 3,
    bank,
    encoding: encoded.encoding,
    chunks: chunks.length,
    serializedLength: serialized.length,
  })
}

/** Template workspace stored by Feishu for this plugin in this Base (survives reloads). */
export async function loadHostWorkspaceText(): Promise<string | null> {
  let v3Error: unknown = null
  try {
    const value = await loadV3HostWorkspace()
    if (value) return value
  } catch (error) {
    // Fall back to the last complete v2 snapshot when a v3 write was interrupted.
    v3Error = error
  }

  const value = await getHostValue(LEGACY_HOST_WORKSPACE_KEY)
  if (typeof value === 'string' && value) return value
  // 新格式读失败（多半是飞书响应慢）且没有旧格式备份：报错，不要当成“飞书里没有模板”。
  if (v3Error) throw v3Error
  return null
}

export function saveHostWorkspaceText(serialized: string): Promise<void> {
  const save = hostSaveQueue.then(() => saveV3HostWorkspace(serialized))
  hostSaveQueue = save.catch(() => undefined)
  return save
}

export const hasHostWorkspaceStorage = true
