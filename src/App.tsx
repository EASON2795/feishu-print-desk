import {
  Component,
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
  type DragEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type ReactNode,
} from 'react'
import './App.css'
import {
  getMockDataSourceSchema,
  loadDataSourceSchema,
  locateOfficialDataSource,
  loadHostWorkspaceText,
  saveHostWorkspaceText,
  loadPiSnapshot,
  loadSyncedTemplate,
  notifyHost,
  pickPiRecordIds,
  subscribeSelectionChange,
} from '@runtime-host'
import { getMockPiSnapshot } from './mockData'
import { importDataFile } from './dataImport'
import { DEFAULT_TEST_TEMPLATE, DOCUMENT_KIND_LABELS } from './piConfig'
import {
  checkLocalPrint,
  getPrintRuntimeLabel,
  printDirectly,
} from './localPrint'
import { exportLongImage, exportVectorPdf, preloadExportFont } from './localExport'
import { exportWordDocument } from './wordExport'
import { exportExcelDocument } from './excelExport'
import { buildPrintDocument } from './printDocument'
import {
  isPhoneUsable,
  loadLocalPrinterSettings,
  loadPrinterSettings,
  resolvePrinterProfile,
  savePrinterSettings,
} from './printerProfiles'
import type { PrinterProfile, PrinterSettings } from './types'
import {
  bindFieldToDesignTarget,
  getDesignTargetText,
  getMissingStaticTemplateImageCount,
  makeDesignerReadyTemplate,
  updateDesignTargetText,
  updateStaticTemplateImage,
  listOriginalStaticImages,
  type DesignerFieldSource,
} from './designerTemplate'
import {
  appendImportedTemplates,
  copyTemplate,
  createBlankTemplate,
  loadTemplateWorkspace,
  mergeTemplates,
  normalizeTemplateForSave,
  removeCustomTemplate,
  saveTemplateWorkspace,
  serializeTemplateWorkspace,
  readLocalWorkspaceText,
  getWorkspaceSavedAt,
  countWorkspaceTemplates,
  mergeTemplateWorkspaces,
  clearDeletedTemplates,
  type TemplateWorkspace,
} from './templateStore'
import { importTemplateFromText } from './templateImport'
import {
  COMMERCIAL_INVOICE_TEMPLATE_ID,
  OFFICIAL_LAYOUT_TEMPLATE_ID,
  PACKING_LIST_TEMPLATE_ID,
  PROFORMA_INVOICE_TEMPLATE_ID,
  type DataSourceSchema,
  type DocumentKind,
  type ItemColumnKey,
  type OfficialPrintValue,
  type PageMode,
  type PdfServiceStatus,
  type PiPrintPayload,
  type PiSnapshot,
  type TemplateDesignOverrides,
  type PrintTemplate,
  type TemplateLayoutSettings,
  type TemplateNodeStyleOverride,
  type TemplateStaticImageAsset,
  type TemplateTextSettings,
  type TextAlign,
  type ValidationIssue,
} from './types'

type ActivePanel = 'print' | 'templates'
type OutputAction = 'print' | 'export-pdf' | 'export-image' | 'export-word' | 'export-excel'
type ToolbarMenuId = 'more' | 'export'

type DiagnosticEvent = {
  id: string
  level: 'info' | 'warning' | 'error'
  message: string
  detail?: string
  createdAt: string
}

type TemplateImportNotice = {
  tone: 'info' | 'success' | 'warning' | 'error'
  message: string
  details?: TemplateImportDetail[]
}

type TemplateImportDetail = {
  fileName: string
  status: 'success' | 'error'
  message: string
}

type TemplateImportProgress = {
  completed: number
  currentFileName: string
  total: number
}

type RuntimeInfo = {
  href: string
  protocol: string
  userAgent: string
  language: string
  viewport: string
  secureContext: boolean
  inIframe: boolean
}

type DesignerSelection = {
  designId: string
  kind: string
  tableId: string
}

type DesignerMessage = Partial<DesignerSelection> & {
  type?: string
  field?: DesignerFieldSource
  widths?: number[]
  xMm?: number
  yMm?: number
}

type DesignerTableInfo = {
  id: string
  label: string
  columnWidths: number[]
}

type DesignerImageInfo = {
  id: string
  label: string
  fileName?: string
  hasSource: boolean
  offsetXMm: number
  offsetYMm: number
  widthMm: number
}

const PAGE_MODE_LABELS: Record<PageMode, string> = {
  'a4-auto': 'A4 自动分页',
  continuous: '连续长页面',
  'fit-one-page': '缩放到一页 A4',
}

const ITEM_COLUMN_LABELS: Record<ItemColumnKey, string> = {
  itemName: '品名列',
  specification: '规格列',
  quantity: '数量列',
  unit: '单位列',
  unitPrice: '单价列',
  subtotal: '金额列',
}

const MAX_DIAGNOSTIC_EVENTS = 8
const MAX_TEMPLATE_FILE_SIZE_BYTES = 2 * 1024 * 1024
const MAX_TEMPLATE_IMPORT_FILES = 20
const MAX_TEMPLATE_IMPORT_TOTAL_BYTES = 4 * 1024 * 1024
const MAX_STATIC_TEMPLATE_IMAGE_FILE_BYTES = 5 * 1024 * 1024
const MAX_STATIC_TEMPLATE_IMAGE_STORED_BYTES = 500 * 1024
const MAX_STATIC_TEMPLATE_IMAGE_PIXELS = 4_000_000
const MAX_STATIC_TEMPLATE_IMAGES_PER_TEMPLATE_BYTES = 1024 * 1024
const CHROME_SCHEMA_TIMEOUT_MS = 3000
const FEISHU_SELECTION_TIMEOUT_MS = 20_000
const FEISHU_SCHEMA_TIMEOUT_MS = 12_000
const DATA_SOURCE_CONFIRMATION_LABEL = '当前 Base 数据源确认'
const FONT_OPTIONS = [
  { label: '默认字体', value: '' },
  { label: 'Arial', value: 'Arial, sans-serif' },
  { label: '微软雅黑', value: '"Microsoft YaHei", sans-serif' },
  { label: '苹方', value: '"PingFang SC", sans-serif' },
  { label: 'Times New Roman', value: '"Times New Roman", serif' },
]

function App() {
  const isChromeExtension = isChromeExtensionRuntime()
  const chromeBridgeLoadedRef = useRef(false)
  const selectionReadSequenceRef = useRef(0)
  const selectionLoadCountRef = useRef(0)
  const selectionReloadTokenRef = useRef(0)
  const selectionReloadPendingRef = useRef(false)
  const recordPickerInFlightRef = useRef(false)
  const activeTemplateRef = useRef<PrintTemplate | null>(null)
  const deleteTemplateTriggerRef = useRef<HTMLButtonElement | null>(null)
  const moreMenuWrapRef = useRef<HTMLDivElement | null>(null)
  const moreMenuTriggerRef = useRef<HTMLButtonElement | null>(null)
  const exportMenuWrapRef = useRef<HTMLDivElement | null>(null)
  const exportMenuTriggerRef = useRef<HTMLButtonElement | null>(null)
  const restoreExportFocusRef = useRef(false)
  const templateImportInFlightRef = useRef(false)
  const dataSourceRepairStartedRef = useRef(false)
  const templateWorkspaceRef = useRef<TemplateWorkspace | null>(null)
  const [snapshot, setSnapshot] = useState<PiSnapshot | null>(null)
  const [isLoading, setIsLoading] = useState(true)
  const [isSelectionReloadPending, setIsSelectionReloadPending] = useState(false)
  const [busyAction, setBusyAction] = useState<OutputAction | null>(null)
  const [pdfStatus, setPdfStatus] = useState<PdfServiceStatus>('checking')
  const [message, setMessage] = useState<string | null>(null)
  const [templateSaveError, setTemplateSaveError] = useState<string | null>(null)
  const hostStorageAvailableRef = useRef(false)
  const hostSaveFailedRef = useRef(false)
  const [hostStorageState, setHostStorageState] = useState<
    'checking' | 'ready' | 'saving' | 'saved' | 'error' | 'unavailable'
  >(isChromeExtension ? 'unavailable' : 'checking')
  const [dataSourceSchema, setDataSourceSchema] = useState<DataSourceSchema | null>(null)
  const [hasResolvedDataSourceSchema, setHasResolvedDataSourceSchema] = useState(false)
  const [activePanel, setActivePanel] = useState<ActivePanel>('print')
  const [isControlPanelCollapsed, setIsControlPanelCollapsed] = useState(
    () => typeof window !== 'undefined' && window.innerWidth < 860,
  )
  const [showDiagnostics, setShowDiagnostics] = useState(false)
  const [openToolbarMenu, setOpenToolbarMenu] = useState<ToolbarMenuId | null>(null)
  const [templateSearch, setTemplateSearch] = useState('')
  const [diagnosticEvents, setDiagnosticEvents] = useState<DiagnosticEvent[]>(() => [
    createDiagnosticEvent(
      'info',
      isChromeExtension ? 'Chrome 打印台正在查找飞书同步数据。' : '插件页面已开始加载。',
    ),
  ])
  const [templateWorkspace, setTemplateWorkspace] = useState<TemplateWorkspace>(() => {
    const initialWorkspace = loadTemplateWorkspace()
    templateWorkspaceRef.current = initialWorkspace
    return initialWorkspace
  })

  useEffect(() => {
    // 插件打开 3 秒后在后台下载导出字体，点导出时就不用再等。
    const timer = window.setTimeout(preloadExportFont, 3000)
    return () => window.clearTimeout(timer)
  }, [])

  useEffect(() => {
    if (busyAction || !restoreExportFocusRef.current) {
      return
    }
    restoreExportFocusRef.current = false
    window.setTimeout(() => exportMenuTriggerRef.current?.focus(), 0)
  }, [busyAction])
  const [bridgedTemplate, setBridgedTemplate] = useState<PrintTemplate | null>(null)
  const [editingTemplate, setEditingTemplate] = useState<PrintTemplate | null>(null)
  const [pendingDeleteTemplate, setPendingDeleteTemplate] = useState<PrintTemplate | null>(null)
  const [pendingBulkDelete, setPendingBulkDelete] = useState<PrintTemplate[] | null>(null)
  const [bulkDeleteDoneSignal, setBulkDeleteDoneSignal] = useState(0)
  const [templateNotice, setTemplateNotice] = useState<string | null>(null)
  const [templateImportNotice, setTemplateImportNotice] = useState<TemplateImportNotice | null>(null)
  const [templateImportProgress, setTemplateImportProgress] =
    useState<TemplateImportProgress | null>(null)
  const [isTemplateImporting, setIsTemplateImporting] = useState(false)
  const [templateImportFocusRequest, setTemplateImportFocusRequest] = useState(0)

  useEffect(() => {
    templateWorkspaceRef.current = templateWorkspace
  }, [templateWorkspace])

  useEffect(() => {
    if (!templateImportFocusRequest || activePanel !== 'templates') {
      return
    }
    document
      .querySelector<HTMLElement>('[data-template-import-focus-target]')
      ?.focus()
  }, [activePanel, templateImportFocusRequest])

  const cancelTemplateDelete = useCallback(() => {
    setPendingDeleteTemplate(null)
    window.setTimeout(() => {
      if (deleteTemplateTriggerRef.current?.isConnected) {
        deleteTemplateTriggerRef.current.focus()
      }
    }, 0)
  }, [])

  useEffect(() => {
    if (typeof window === 'undefined') {
      return undefined
    }

    const narrowPanel = window.matchMedia('(max-width: 859px)')
    const syncPanelLayout = (event: MediaQueryListEvent | MediaQueryList) => {
      setIsControlPanelCollapsed(event.matches)
    }

    syncPanelLayout(narrowPanel)
    narrowPanel.addEventListener('change', syncPanelLayout)
    return () => narrowPanel.removeEventListener('change', syncPanelLayout)
  }, [])

  useEffect(() => {
    if (!openToolbarMenu) {
      return undefined
    }

    const activeWrap = openToolbarMenu === 'more' ? moreMenuWrapRef.current : exportMenuWrapRef.current
    const closeWhenOutside = (event: PointerEvent | FocusEvent) => {
      if (event.target instanceof Node && !activeWrap?.contains(event.target)) {
        setOpenToolbarMenu(null)
      }
    }

    document.addEventListener('pointerdown', closeWhenOutside)
    document.addEventListener('focusin', closeWhenOutside)
    return () => {
      document.removeEventListener('pointerdown', closeWhenOutside)
      document.removeEventListener('focusin', closeWhenOutside)
    }
  }, [openToolbarMenu])

  useEffect(() => {
    if (!templateNotice) {
      return undefined
    }

    const timeout = window.setTimeout(() => setTemplateNotice(null), 4500)
    return () => window.clearTimeout(timeout)
  }, [templateNotice])

  const templates = useMemo(
    () => mergeTemplates(templateWorkspace.customTemplates),
    [templateWorkspace.customTemplates],
  )
  const localActiveTemplate = useMemo(
    () =>
      templates.find((template) => template.id === templateWorkspace.activeTemplateId) ??
      templates[0],
    [templates, templateWorkspace.activeTemplateId],
  )
  const activeTemplate = bridgedTemplate ?? localActiveTemplate
  const requiresTemplateSelection = Boolean(templateWorkspace.retiredActiveTemplateId)
  const isDemoMode = shouldUseDemoData()
  const trustedDataSourceSchema =
    dataSourceSchema && (dataSourceSchema.source === 'feishu' || isDemoMode)
      ? dataSourceSchema
      : null
  activeTemplateRef.current = activeTemplate
  const pendingRemoteImageCount = new Set(
    templateWorkspace.customTemplates.flatMap((template) =>
      listOriginalStaticImages(template).map((item) => item.url),
    ),
  ).size
  const previewTemplate =
    activePanel === 'templates' && editingTemplate ? editingTemplate : activeTemplate
  const runtimeInfo = useMemo(() => collectRuntimeInfo(), [])
  const currentInvoiceNo =
    snapshot?.payload.documents[0]?.fields.invoiceNo ||
    snapshot?.payload.documents[0]?.recordId ||
    '等待当前单据数据'
  const currentItemCount =
    snapshot?.payload.documents.reduce((total, document) => total + document.items.length, 0) ?? 0

  const addDiagnosticEvent = useCallback(
    (level: DiagnosticEvent['level'], message: string, detail?: string) => {
      setDiagnosticEvents((current) =>
        [createDiagnosticEvent(level, message, detail), ...current].slice(0, MAX_DIAGNOSTIC_EVENTS),
      )
    },
    [],
  )

  const loadCurrentSelection = useCallback(async () => {
    const selectionReadSequence = ++selectionReadSequenceRef.current
    const selectionReloadToken = selectionReloadTokenRef.current
    const templateAtStart = activeTemplate
    const isStaleSelectionLoad = () =>
      selectionReadSequence !== selectionReadSequenceRef.current ||
      activeTemplateRef.current !== templateAtStart
    selectionLoadCountRef.current += 1
    setIsLoading(true)
    setMessage(null)
    addDiagnosticEvent(
      'info',
      isChromeExtension ? '开始接收飞书插件同步数据。' : '开始读取飞书当前记录。',
    )

    try {
      // 飞书偶尔正忙（例如刚打开时在读写模板），一次超时就再试，最多 3 次。
      let nextSnapshot: PiSnapshot | null = null
      let lastLoadError: unknown = null
      for (let attempt = 0; attempt < 3 && !nextSnapshot; attempt += 1) {
        try {
          nextSnapshot = await withTimeout(loadPiSnapshot(activeTemplate), FEISHU_SELECTION_TIMEOUT_MS)
        } catch (loadError) {
          lastLoadError = loadError
          if (isStaleSelectionLoad()) return
          if (attempt < 2) {
            addDiagnosticEvent('warning', `读取飞书记录超时，正在重试（第 ${attempt + 2} 次）。`)
            await new Promise((resolve) => window.setTimeout(resolve, 1500))
          }
        }
      }
      if (!nextSnapshot) {
        throw lastLoadError instanceof Error ? lastLoadError : new Error('无法连接飞书插件容器。')
      }
      if (isStaleSelectionLoad()) {
        return
      }
      setSnapshot(nextSnapshot)
      if (isChromeExtension) {
        const [nextSchema, nextTemplate] = await Promise.all([
          withTimeout(loadDataSourceSchema(), CHROME_SCHEMA_TIMEOUT_MS),
          withTimeout(loadSyncedTemplate(), CHROME_SCHEMA_TIMEOUT_MS),
        ])
        if (isStaleSelectionLoad()) {
          return
        }
        setDataSourceSchema(nextSchema)
        setHasResolvedDataSourceSchema(true)
        setBridgedTemplate(nextTemplate)
      }
      if (selectionReloadToken === selectionReloadTokenRef.current) {
        selectionReloadPendingRef.current = false
        setIsSelectionReloadPending(false)
      }
      addDiagnosticEvent(
        'info',
        isChromeExtension
          ? `已接收飞书勾选数据：${nextSnapshot.payload.documents.length} 条单据。`
          : `飞书数据读取完成：${nextSnapshot.payload.documents.length} 条单据。`,
        `来源：${nextSnapshot.context.source}；表：${nextSnapshot.context.mainTableName}；视图：${nextSnapshot.context.viewName}`,
      )
    } catch (hostError) {
      if (isStaleSelectionLoad()) {
        return
      }
      const fallbackMessage =
        hostError instanceof Error ? hostError.message : '无法连接飞书插件容器。'
      setMessage(fallbackMessage)
      if (selectionReloadToken === selectionReloadTokenRef.current) {
        selectionReloadPendingRef.current = false
        setIsSelectionReloadPending(false)
      }
      if (shouldUseDemoData()) {
        setSnapshot(getMockPiSnapshot(fallbackMessage))
        addDiagnosticEvent('warning', '未连接飞书，已进入明确启用的演示模式。', formatUnknownError(hostError))
      } else {
        setSnapshot(null)
        addDiagnosticEvent('error', '读取飞书数据失败，已停止打印。', formatUnknownError(hostError))
      }
    } finally {
      selectionLoadCountRef.current = Math.max(0, selectionLoadCountRef.current - 1)
      if (selectionLoadCountRef.current === 0) {
        setIsLoading(false)
      }
    }
  }, [activeTemplate, addDiagnosticEvent, isChromeExtension])

  useEffect(() => {
    if (!isChromeExtension) {
      void loadCurrentSelection()
    }
  }, [isChromeExtension, loadCurrentSelection])

  useEffect(() => {
    if (!isChromeExtension || chromeBridgeLoadedRef.current) {
      return
    }

    chromeBridgeLoadedRef.current = true
    void loadCurrentSelection()
  }, [isChromeExtension, loadCurrentSelection])

  useEffect(() => {
    if (isChromeExtension) {
      return
    }

    let isMounted = true

    async function loadSchema() {
      try {
        const schema = await withTimeout(
          loadDataSourceSchema([
            activeTemplate.mainTableName,
            activeTemplate.itemTableName,
            snapshot?.context.mainTableName ?? '',
          ]),
          FEISHU_SCHEMA_TIMEOUT_MS,
        )
        if (isMounted) {
          setDataSourceSchema(schema)
          setHasResolvedDataSourceSchema(true)
          addDiagnosticEvent(
            schema.source === 'feishu' ? 'info' : 'warning',
            schema.source === 'feishu' ? '飞书字段结构读取完成。' : '飞书字段结构读取失败，已使用样例结构。',
            `表数量：${schema.tables.length}`,
          )
        }
      } catch (error) {
        if (isMounted) {
          if (shouldUseDemoData()) {
            const fallbackSchema = getMockDataSourceSchema()
            setDataSourceSchema(fallbackSchema)
            setHasResolvedDataSourceSchema(true)
            addDiagnosticEvent('warning', '演示模式已使用样例字段结构。', formatUnknownError(error))
          } else {
            setDataSourceSchema(null)
            setHasResolvedDataSourceSchema(true)
            addDiagnosticEvent('error', '字段结构读取失败。', formatUnknownError(error))
          }
        }
      }
    }

    void loadSchema()

    return () => {
      isMounted = false
    }
  }, [
    activeTemplate.itemTableName,
    activeTemplate.mainTableName,
    addDiagnosticEvent,
    isChromeExtension,
    snapshot?.context.mainTableName,
  ])

  // Feishu keeps plugin data per Base via bitable.bridge; localStorage inside the
  // plugin iframe can be wiped on reload, which is why templates "disappeared".
  useEffect(() => {
    if (isChromeExtension) {
      return
    }
    let isMounted = true
    const workspaceAtHostLoadStart = templateWorkspaceRef.current
    loadHostWorkspaceText().then(
      (hostText) => {
        if (!isMounted) return
        hostStorageAvailableRef.current = true
        setHostStorageState('ready')
        const localText = readLocalWorkspaceText()
        const hostSavedAt = getWorkspaceSavedAt(hostText)
        const localSavedAt = getWorkspaceSavedAt(localText)
        const hostCount = countWorkspaceTemplates(hostText)
        const localCount = countWorkspaceTemplates(localText)
        if (hostText && localText && hostCount && localCount) {
          const hostWorkspace = loadTemplateWorkspace(hostText)
          const localWorkspace = loadTemplateWorkspace(localText)
          let restored = mergeTemplateWorkspaces(
            hostSavedAt >= localSavedAt ? hostWorkspace : localWorkspace,
            hostSavedAt >= localSavedAt ? localWorkspace : hostWorkspace,
          )
          const latestWorkspace = templateWorkspaceRef.current
          if (latestWorkspace && latestWorkspace !== workspaceAtHostLoadStart) {
            // Host reads are asynchronous. Preserve template edits (including
            // newly embedded stamps) made while the Feishu copy was loading.
            restored = mergeTemplateWorkspaces(latestWorkspace, restored)
          }
          const mergedText = saveTemplateWorkspace(restored, { requireLocal: false })
          dataSourceRepairStartedRef.current = false
          templateWorkspaceRef.current = restored
          setTemplateWorkspace(restored)
          // 合并结果和飞书里已有的一样时不要再整包上传（约 2MB）：
          // 上传期间飞书连接很忙，读取勾选记录会超时，表现为“插件打开后没反应”。
          if (JSON.stringify(restored.customTemplates) !== JSON.stringify(hostWorkspace.customTemplates)) {
            persistWorkspaceToHost(mergedText)
          }
          addDiagnosticEvent(
            'info',
            `已合并飞书和本机模板，共 ${restored.customTemplates.length} 个。`,
          )
        } else if (hostText && hostCount) {
          let restored = loadTemplateWorkspace(hostText)
          const latestWorkspace = templateWorkspaceRef.current
          const hasConcurrentWorkspaceChange = Boolean(
            latestWorkspace && latestWorkspace !== workspaceAtHostLoadStart,
          )
          if (latestWorkspace && hasConcurrentWorkspaceChange) {
            restored = mergeTemplateWorkspaces(latestWorkspace, restored)
          }
          const restoredText = saveTemplateWorkspace(restored, { requireLocal: false })
          if (hasConcurrentWorkspaceChange) {
            persistWorkspaceToHost(restoredText)
          }
          dataSourceRepairStartedRef.current = false
          templateWorkspaceRef.current = restored
          setTemplateWorkspace(restored)
          addDiagnosticEvent('info', `已从飞书恢复 ${hostCount} 个模板。`)
        } else if (localText && localCount) {
          // First run after upgrading: move templates from the browser cache into Feishu.
          const latestWorkspace = templateWorkspaceRef.current
          const textToPersist =
            latestWorkspace && latestWorkspace !== workspaceAtHostLoadStart
              ? saveTemplateWorkspace(latestWorkspace, { requireLocal: false })
              : localText
          persistWorkspaceToHost(textToPersist)
          addDiagnosticEvent('info', `已把本机 ${localCount} 个模板同步到飞书。`)
        }
      },
      (error) => {
        if (!isMounted) return
        hostStorageAvailableRef.current = false
        setHostStorageState('unavailable')
        addDiagnosticEvent('warning', '飞书存储不可用，模板只保存在本机浏览器。', formatUnknownError(error))
      },
    )
    return () => {
      isMounted = false
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  // Re-bind imported templates the way the original plugin does: by locating the
  // table that owns the referenced fields. Repairs templates that earlier versions
  // bound to whatever table happened to be open during import.
  useEffect(() => {
    if (
      !hasResolvedDataSourceSchema ||
      !trustedDataSourceSchema ||
      trustedDataSourceSchema.source !== 'feishu' ||
      dataSourceRepairStartedRef.current
    ) {
      return
    }
    // 只修复真正没有绑定、或绑定的表已不存在的模板。插件启动时只读取当前表（和它关联的表）的字段，
    // 其他表的字段列表是空的；不能因此把已绑定好的模板改绑到当前打开的表上（2026-11-30 修复：
    // 在“发票装箱单”表里打开插件，会把 PI 模板误改绑到发票表）。
    const candidates = templateWorkspace.customTemplates.filter((template) => {
      if (!template.officialTemplate) return false
      const mainTableName = template.mainTableName?.trim() ?? ''
      const itemTableName = template.itemTableName?.trim() ?? ''
      if (!mainTableName || !itemTableName || !template.linkedItemsFieldName?.trim()) return true
      const mainTable = trustedDataSourceSchema.tables.find((table) => table.name === mainTableName)
      const itemTable = trustedDataSourceSchema.tables.find((table) => table.name === itemTableName)
      if (!mainTable || !itemTable) return true
      if (!mainTable.fields.length || !itemTable.fields.length) return false
      return getMissingTemplateDataSourceBindings(template, trustedDataSourceSchema).length > 0
    })
    if (!candidates.length) {
      return
    }
    dataSourceRepairStartedRef.current = true

    void (async () => {
      let workingSchema: DataSourceSchema | null = trustedDataSourceSchema
      const repaired = new Map<string, PrintTemplate>()
      for (const template of candidates) {
        try {
          const located = await locateOfficialDataSource(template, workingSchema)
          workingSchema = located.schema
          if (!located.match) continue
          const rebound = suggestImportedTemplateBindings(
            { ...template, mainTableName: '', itemTableName: '', linkedItemsFieldName: '' },
            workingSchema,
            located.match.mainTableName,
          )
          if (!getMissingTemplateDataSourceBindings(rebound, workingSchema).length) {
            repaired.set(template.id, rebound)
          }
        } catch (error) {
          addDiagnosticEvent('warning', `模板「${template.name}」自动识别数据源失败。`, formatUnknownError(error))
        }
      }
      if (workingSchema && workingSchema !== trustedDataSourceSchema) {
        setDataSourceSchema(workingSchema)
      }
      if (!repaired.size) return
      const currentWorkspace = templateWorkspaceRef.current ?? templateWorkspace
      const nextWorkspace: TemplateWorkspace = {
        ...currentWorkspace,
        customTemplates: currentWorkspace.customTemplates.map((template) => {
          const rebound = repaired.get(template.id)
          if (!rebound) return template
          // Data-source discovery is asynchronous. Only merge the discovered
          // binding fields into the latest template so a stamp/logo uploaded
          // while discovery was running cannot be replaced by the stale copy.
          const nextTemplate = {
            ...template,
            mainTableName: rebound.mainTableName,
            itemTableName: rebound.itemTableName,
            linkedItemsFieldName: rebound.linkedItemsFieldName,
            rendererTemplateId: rebound.rendererTemplateId,
          }
          return {
            ...nextTemplate,
            status:
              getMissingTemplateDataSourceBindings(nextTemplate, workingSchema).length ||
              getMissingStaticTemplateImageCount(nextTemplate)
                ? 'draft'
                : 'ready',
          }
        }),
      }
      commitTemplateWorkspace(nextWorkspace)
      setTemplateNotice(`已自动识别 ${repaired.size} 个模板的数据表，可以直接选择记录打印。`)
      addDiagnosticEvent(
        'info',
        '已按字段自动识别模板数据源。',
        [...repaired.values()].map((template) => `${template.name} → ${template.mainTableName}`).join('；'),
      )
    })()
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [hasResolvedDataSourceSchema, trustedDataSourceSchema, templateWorkspace.customTemplates])

  useEffect(() => {
    const recoveredTemplateIds = templateWorkspace.recoveredOfficialRendererTemplateIds
    if (!hasResolvedDataSourceSchema || !recoveredTemplateIds?.length) {
      return
    }

    const recoveredIdSet = new Set(recoveredTemplateIds)
    const customTemplates = templateWorkspace.customTemplates.map((template) =>
      recoveredIdSet.has(template.id)
        ? suggestImportedTemplateBindings(
            template,
            trustedDataSourceSchema,
            undefined,
            DEFAULT_TEST_TEMPLATE,
          )
        : template,
    )
    const nextWorkspace: TemplateWorkspace = {
      ...templateWorkspace,
      customTemplates,
      recoveredOfficialRendererTemplateIds: undefined,
    }

    try {
      persistWorkspaceToHost(
        saveTemplateWorkspace(nextWorkspace, { requireLocal: !hostStorageAvailableRef.current }),
      )
      templateWorkspaceRef.current = nextWorkspace
      setTemplateWorkspace(nextWorkspace)
      setTemplateNotice(
        customTemplates.some(
          (template) => recoveredIdSet.has(template.id) && template.status === 'ready',
        )
          ? '已自动修复旧模板的 PDF 版式和数据源，可以直接重新选择记录。'
          : '已恢复旧模板的 PDF 版式；请点“修改”补齐主表、明细表和关联字段。',
      )
      addDiagnosticEvent('info', '已自动恢复旧版导入模板。')
    } catch (storageError) {
      templateWorkspaceRef.current = nextWorkspace
      setTemplateWorkspace(nextWorkspace)
      setMessage('模板已在当前页面修复，但浏览器本地存储失败；刷新后可能需要再次修复。')
      addDiagnosticEvent('error', '修复后的模板没有写入本地存储。', formatUnknownError(storageError))
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    addDiagnosticEvent,
    hasResolvedDataSourceSchema,
    templateWorkspace,
    trustedDataSourceSchema,
  ])

  useEffect(() => {
    let reloadTimer: number | undefined
    const unsubscribe = subscribeSelectionChange(() => {
      if (recordPickerInFlightRef.current) {
        return
      }
      selectionReloadTokenRef.current += 1
      selectionReloadPendingRef.current = true
      setIsSelectionReloadPending(true)
      selectionReadSequenceRef.current += 1
      window.clearTimeout(reloadTimer)
      reloadTimer = window.setTimeout(() => {
        void loadCurrentSelection()
      }, 300)
    })

    return () => {
      window.clearTimeout(reloadTimer)
      unsubscribe()
    }
  }, [isChromeExtension, loadCurrentSelection])

  useEffect(() => {
    let isMounted = true

    async function probe() {
      setPdfStatus('checking')
      const online = await checkLocalPrint()
      if (isMounted) {
        setPdfStatus(online ? 'online' : 'offline')
        addDiagnosticEvent(
          online ? 'info' : 'warning',
          online ? '本地打印功能可用。' : '本地打印功能不可用。',
          `处理方式：${getPrintRuntimeLabel()}`,
        )
      }
    }

    void probe()

    return () => {
      isMounted = false
    }
  }, [addDiagnosticEvent])

  useEffect(() => {
    const handleError = (event: ErrorEvent) => {
      addDiagnosticEvent('error', '客户端脚本错误。', event.message)
    }
    const handleUnhandledRejection = (event: PromiseRejectionEvent) => {
      addDiagnosticEvent('error', '客户端异步错误。', formatUnknownError(event.reason))
    }

    window.addEventListener('error', handleError)
    window.addEventListener('unhandledrejection', handleUnhandledRejection)

    return () => {
      window.removeEventListener('error', handleError)
      window.removeEventListener('unhandledrejection', handleUnhandledRejection)
    }
  }, [addDiagnosticEvent])

  const [printerSettings, setPrinterSettings] = useState<PrinterSettings>(() => loadLocalPrinterSettings())
  const [showPrinterEditor, setShowPrinterEditor] = useState(false)
  useEffect(() => {
    let alive = true
    // 先用本机备份；稍后再读飞书里共享的打印人员，避免和模板读取抢占飞书存储。
    const timer = window.setTimeout(() => {
      void loadPrinterSettings().then((settings) => {
        if (alive) setPrinterSettings(settings)
      })
    }, 10_000)
    return () => {
      alive = false
      window.clearTimeout(timer)
    }
  }, [])
  const updatePrinterSettings = useCallback((next: PrinterSettings) => {
    setPrinterSettings(next)
    void savePrinterSettings(next)
  }, [])
  const printPayload = useMemo(() => {
    const payload = buildPayloadForTemplate(snapshot?.payload ?? null, previewTemplate)
    return payload ? { ...payload, printer: printerSettings } : null
  }, [snapshot, previewTemplate, printerSettings])
  const templateIssues = useMemo(
    () => getTemplateIssues(activeTemplate, requiresTemplateSelection, trustedDataSourceSchema),
    [activeTemplate, requiresTemplateSelection, trustedDataSourceSchema],
  )
  const allIssues = useMemo(
    () => [...(snapshot?.issues ?? []).map(relaxEmptyDataIssue), ...templateIssues],
    [snapshot, templateIssues],
  )
  const blockers = useMemo(
    () => allIssues.filter((issue) => issue.severity === 'blocker'),
    [allIssues],
  )
  const wrongTableIssue = useMemo(
    () => blockers.find((issue) => issue.code === 'wrong-table'),
    [blockers],
  )
  const noRecordsIssue = useMemo(
    () => blockers.find((issue) => issue.code === 'no-records'),
    [blockers],
  )
  const templateDataSourceIssue = useMemo(
    () => blockers.find((issue) => issue.code === 'template-data-source-incomplete'),
    [blockers],
  )
  const warnings = useMemo(
    () => allIssues.filter((issue) => issue.severity !== 'blocker'),
    [allIssues],
  )
  const previewHtml = useMemo(
    () => (printPayload?.documents.length ? buildPrintDocument(printPayload) : ''),
    [printPayload],
  )
  const isDesignerMode = activePanel === 'templates' && Boolean(editingTemplate?.officialTemplate)
  const canRenderPdf =
    Boolean(printPayload?.documents.length) &&
    blockers.length === 0 &&
    pdfStatus === 'online' &&
    !isLoading &&
    !isSelectionReloadPending &&
    !isTemplateImporting &&
    !busyAction
  const canPickRecords =
    !isChromeExtension &&
    !isDemoMode &&
    Boolean(snapshot) &&
    !isLoading &&
    !isTemplateImporting

  async function handlePrint() {
    if (!printPayload || !canRenderPdf) {
      return
    }

    await runOutputAction('print', async () => {
      void notifyHost('正在打开系统打印对话框。')
      await printDirectly(printPayload)
    })
  }

  async function handleExportPdf() {
    setOpenToolbarMenu(null)
    if (!printPayload || !canRenderPdf) {
      return
    }

    await runOutputAction('export-pdf', async () => {
      // 本地测试版：在页面内直接生成文字可选中的 PDF（矢量文字），不需要弹出窗口，也不再是截图。
      const kind = await exportVectorPdf(printPayload)
      if (kind === 'image') {
        setTemplateNotice('PDF 已生成，已开始下载。这台电脑下载导出字体太慢，这次导出的是图片版 PDF（文字不能选中复制，打印效果一样）。')
        addDiagnosticEvent('warning', '导出字体下载超时，已改用图片版 PDF。')
        void notifyHost('PDF 已生成，已开始下载。')
        return
      }
      setTemplateNotice('PDF 已生成，已开始下载（文字可选中、可复制）。')
      void notifyHost('PDF 已生成，已开始下载。')
    })
  }

  async function handleExportWord() {
    setOpenToolbarMenu(null)
    if (!printPayload || !canRenderPdf) {
      return
    }

    await runOutputAction('export-word', async () => {
      await exportWordDocument(printPayload)
      setTemplateNotice('Word 文件已生成，已开始下载（可以直接在 Word / WPS 里修改内容）。')
      void notifyHost('Word 文件已生成，已开始下载。')
    })
  }

  async function handleExportExcel() {
    setOpenToolbarMenu(null)
    if (!printPayload || !canRenderPdf) {
      return
    }

    await runOutputAction('export-excel', async () => {
      await exportExcelDocument(printPayload)
      setTemplateNotice('Excel 文件已生成，已开始下载（明细是真数字，合计用公式，改了会自动重算）。')
      void notifyHost('Excel 文件已生成，已开始下载。')
    })
  }

  async function handleExportLongImage() {
    setOpenToolbarMenu(null)
    if (!printPayload || !canRenderPdf) {
      return
    }

    await runOutputAction('export-image', async () => {
      await exportLongImage(printPayload)
      setTemplateNotice('长图已生成，已开始下载。')
      void notifyHost('长图已生成，已开始下载。')
    })
  }

  async function runOutputAction(label: OutputAction, action: () => Promise<void>) {
    restoreExportFocusRef.current = label === 'export-pdf' || label === 'export-image'
    setBusyAction(label)
    setMessage(null)
    setTemplateNotice(null)

    try {
      await action()
    } catch (actionError) {
      const actionName = getOutputActionLabel(label)
      const nextMessage = actionError instanceof Error ? actionError.message : `${actionName}失败。`
      setMessage(nextMessage)
      setShowDiagnostics(true)
      addDiagnosticEvent('error', `${actionName}失败。`, formatUnknownError(actionError))
      await notifyHost(nextMessage)
    } finally {
      setBusyAction(null)
    }
  }

  function openToolbarMenuAndFocus(menu: ToolbarMenuId, edge: 'first' | 'last' = 'first') {
    setOpenToolbarMenu(menu)
    window.setTimeout(() => {
      const menuElement = (menu === 'more' ? moreMenuWrapRef.current : exportMenuWrapRef.current)?.querySelector<HTMLElement>(
        '[role="menu"]',
      )
      const items = getEnabledMenuItems(menuElement ?? null)
      items[edge === 'first' ? 0 : items.length - 1]?.focus()
    }, 0)
  }

  function handleToolbarTriggerKeyDown(event: ReactKeyboardEvent<HTMLButtonElement>, menu: ToolbarMenuId) {
    if (event.key === 'Escape' && openToolbarMenu === menu) {
      event.preventDefault()
      setOpenToolbarMenu(null)
    } else if (event.key === 'ArrowDown') {
      event.preventDefault()
      openToolbarMenuAndFocus(menu, 'first')
    } else if (event.key === 'ArrowUp') {
      event.preventDefault()
      openToolbarMenuAndFocus(menu, 'last')
    }
  }

  function handleToolbarMenuKeyDown(event: ReactKeyboardEvent<HTMLDivElement>, menu: ToolbarMenuId) {
    const items = getEnabledMenuItems(event.currentTarget)
    const currentIndex = items.indexOf(document.activeElement as HTMLElement)
    let nextIndex: number | null = null

    if (event.key === 'ArrowDown') {
      nextIndex = currentIndex < 0 ? 0 : (currentIndex + 1) % items.length
    } else if (event.key === 'ArrowUp') {
      nextIndex = currentIndex < 0 ? items.length - 1 : (currentIndex - 1 + items.length) % items.length
    } else if (event.key === 'Home') {
      nextIndex = 0
    } else if (event.key === 'End') {
      nextIndex = items.length - 1
    } else if (event.key === 'Escape') {
      event.preventDefault()
      setOpenToolbarMenu(null)
      const trigger = menu === 'more' ? moreMenuTriggerRef.current : exportMenuTriggerRef.current
      trigger?.focus()
      return
    } else if (event.key === 'Tab') {
      setOpenToolbarMenu(null)
      return
    }

    if (nextIndex !== null && items.length) {
      event.preventDefault()
      items[nextIndex]?.focus()
    }
  }

  async function handlePickRecords() {
    if (!snapshot) {
      return
    }

    const selectionReadSequence = ++selectionReadSequenceRef.current
    const templateAtStart = activeTemplate
    const isStaleSelectionLoad = () =>
      selectionReadSequence !== selectionReadSequenceRef.current ||
      activeTemplateRef.current !== templateAtStart
    selectionLoadCountRef.current += 1
    recordPickerInFlightRef.current = true
    setIsLoading(true)
    setMessage(null)

    try {
      const recordIds = await pickPiRecordIds(snapshot, activeTemplate.mainTableName)
      if (isStaleSelectionLoad()) {
        return
      }
      const nextSnapshot = await withTimeout(
        loadPiSnapshot(activeTemplate, recordIds),
        FEISHU_SELECTION_TIMEOUT_MS,
      )
      if (isStaleSelectionLoad()) {
        return
      }
      setSnapshot(nextSnapshot)
      addDiagnosticEvent('info', `手动选择记录完成：${recordIds.length} 条。`)
    } catch (pickError) {
      if (isStaleSelectionLoad()) {
        return
      }
      const nextMessage = pickError instanceof Error ? pickError.message : '选择记录失败。'
      setMessage(nextMessage)
      addDiagnosticEvent('error', '选择记录失败。', formatUnknownError(pickError))
      await notifyHost(nextMessage)
    } finally {
      recordPickerInFlightRef.current = false
      selectionLoadCountRef.current = Math.max(0, selectionLoadCountRef.current - 1)
      if (selectionLoadCountRef.current === 0) {
        setIsLoading(false)
      }
    }
  }

  function persistWorkspaceToHost(serialized: string) {
    if (!hostStorageAvailableRef.current) {
      return
    }
    setHostStorageState('saving')
    saveHostWorkspaceText(serialized).then(
      () => {
        hostSaveFailedRef.current = false
        setHostStorageState('saved')
        setTemplateSaveError(null)
      },
      (error) => {
        hostSaveFailedRef.current = true
        const storageMessage = `模板没有同步到飞书：${error instanceof Error ? error.message : '未知错误'}。刷新前请先点“备份模板”。`
        setHostStorageState('error')
        setTemplateSaveError(storageMessage)
        setMessage(storageMessage)
        addDiagnosticEvent('error', '模板写入飞书存储失败。', formatUnknownError(error))
      },
    )
  }

  function commitTemplateWorkspace(nextWorkspace: TemplateWorkspace) {
    try {
      const serialized = saveTemplateWorkspace(nextWorkspace, {
        requireLocal: !hostStorageAvailableRef.current,
      })
      // 只是切换了当前模板（模板内容没变）时不必把全部模板（约 2MB）重新上传到飞书，
      // 否则每点一次模板都要整包写一遍，飞书一慢就会显示“同步飞书失败”。
      const onlyActiveChanged =
        nextWorkspace.customTemplates === templateWorkspaceRef.current?.customTemplates &&
        !hostSaveFailedRef.current
      if (!onlyActiveChanged) {
        persistWorkspaceToHost(serialized)
      }
      setTemplateSaveError(null)
      templateWorkspaceRef.current = nextWorkspace
      setTemplateWorkspace(nextWorkspace)
      return true
    } catch (storageError) {
      const storageMessage =
        storageError instanceof Error
          ? `模板没有保存成功：${storageError.message}`
          : '模板没有保存成功，请检查浏览器是否允许本地存储。'
      setMessage(storageMessage)
      setTemplateSaveError(storageMessage)
      addDiagnosticEvent('error', '模板本地存储失败。', formatUnknownError(storageError))
      return false
    }
  }

  function focusTemplateImportFeedback() {
    setTemplateImportFocusRequest((current) => current + 1)
  }

  function handleUseTemplate(templateId: string) {
    if (templateImportInFlightRef.current) {
      return
    }
    const targetTemplate = templates.find((template) => template.id === templateId)
    if (!targetTemplate || !isTemplateReadyToUse(targetTemplate)) {
      if (targetTemplate) {
        handleEditTemplate(targetTemplate)
        setTemplateNotice('这个模板还是草稿，请确认数据源后点“保存并使用”。')
      }
      return
    }

    const isAlreadyActive = activeTemplate.id === templateId
    setBridgedTemplate(null)
    const didSave = commitTemplateWorkspace({
      ...templateWorkspace,
      activeTemplateId: templateId,
      retiredActiveTemplateId: undefined,
    })
    if (!didSave) {
      return
    }
    selectionReadSequenceRef.current += 1
    selectionReloadTokenRef.current += 1
    selectionReloadPendingRef.current = true
    setIsSelectionReloadPending(true)
    setSnapshot(null)
    setIsLoading(true)
    setActivePanel('print')
    setOpenToolbarMenu(null)
    setMessage(null)
    if (isAlreadyActive) {
      void loadCurrentSelection()
    }
  }

  function handleNewTemplate() {
    if (templateImportInFlightRef.current) {
      return
    }
    setTemplateImportNotice(null)
    setTemplateSaveError(null)
    setEditingTemplate(makeDesignerReadyTemplate(createBlankTemplate()))
    setActivePanel('templates')
    setOpenToolbarMenu(null)
  }

  function handleCopyTemplate(template: PrintTemplate) {
    if (templateImportInFlightRef.current) {
      return
    }
    setTemplateImportNotice(null)
    setTemplateSaveError(null)
    setEditingTemplate(makeDesignerReadyTemplate(copyTemplate(template)))
    setActivePanel('templates')
    setOpenToolbarMenu(null)
  }

  function handleEditTemplate(template: PrintTemplate) {
    if (templateImportInFlightRef.current) {
      return
    }
    setTemplateImportNotice(null)
    setTemplateSaveError(null)
    setEditingTemplate(makeDesignerReadyTemplate(template.isBuiltIn ? copyTemplate(template) : template))
    setActivePanel('templates')
    setOpenToolbarMenu(null)
  }

  async function handleSaveTemplate(template: PrintTemplate) {
    const normalizedTemplate = normalizeTemplateForSave(template)
    const missingBindings = normalizedTemplate.officialTemplate
      ? getMissingTemplateDataSourceBindings(normalizedTemplate, trustedDataSourceSchema)
      : []
    const missingStaticImageCount = getMissingStaticTemplateImageCount(normalizedTemplate)
    const savedTemplate = normalizedTemplate.officialTemplate
      ? {
          ...normalizedTemplate,
          rendererTemplateId: OFFICIAL_LAYOUT_TEMPLATE_ID,
          status:
            missingBindings.length || missingStaticImageCount
              ? ('draft' as const)
              : ('ready' as const),
        }
      : normalizedTemplate
    const isReadyToUse = savedTemplate.status === 'ready'
    const customTemplates = templateWorkspace.customTemplates.some(
      (current) => current.id === savedTemplate.id,
    )
      ? templateWorkspace.customTemplates.map((current) =>
          current.id === savedTemplate.id ? savedTemplate : current,
        )
      : [...templateWorkspace.customTemplates, savedTemplate]

    const didSave = commitTemplateWorkspace({
      activeTemplateId: isReadyToUse
        ? savedTemplate.id
        : templateWorkspace.activeTemplateId === savedTemplate.id
          ? DEFAULT_TEST_TEMPLATE.id
          : templateWorkspace.activeTemplateId,
      customTemplates,
      retiredActiveTemplateId: isReadyToUse
        ? undefined
        : templateWorkspace.retiredActiveTemplateId,
    })
    if (!didSave) {
      return
    }
    if (!isReadyToUse) {
      setEditingTemplate(savedTemplate)
      const nextSteps: string[] = []
      if (missingBindings.includes(DATA_SOURCE_CONFIRMATION_LABEL)) {
        nextSteps.push('等待飞书字段结构读取完成，再重新确认数据源')
      } else if (missingBindings.length) {
        nextSteps.push(`补齐${missingBindings.join('、')}`)
      }
      if (missingStaticImageCount) {
        nextSteps.push(`手动上传 ${missingStaticImageCount} 张固定图片`)
      }
      setTemplateImportNotice({
        tone: 'info',
        message: `草稿“${savedTemplate.name}”已保存，排版文件没有丢失。请${nextSteps.join('，并')}后再次保存。`,
      })
      await notifyHost('模板草稿已保存；请完成数据源和固定图片设置。')
      return
    }

    selectionReadSequenceRef.current += 1
    selectionReloadTokenRef.current += 1
    selectionReloadPendingRef.current = true
    setIsSelectionReloadPending(true)
    setSnapshot(null)
    setIsLoading(true)
    setEditingTemplate(null)
    setActivePanel('print')
    setTemplateNotice(`模板“${savedTemplate.name}”已保存并可打印，正在读取当前选择…`)
  }

  function handleDeleteTemplate(templateId: string) {
    return handleDeleteTemplates([templateId])
  }

  // 一次删除一个或多个模板：只保存一次，飞书里也只上传一次。
  function handleDeleteTemplates(templateIds: string[]) {
    const templatesToDelete = templateIds
      .map((id) => templateWorkspace.customTemplates.find((current) => current.id === id))
      .filter((template): template is PrintTemplate => Boolean(template && !template.isBuiltIn))
    if (!templatesToDelete.length) {
      setMessage('系统测试模板不能删除；可以复制后修改自己的副本。')
      return false
    }

    const deletedIds = new Set(templatesToDelete.map((template) => template.id))
    const deletingEffectiveTemplate = deletedIds.has(activeTemplate.id)
    const nextWorkspace = templatesToDelete.reduce(
      (workspace, template) => removeCustomTemplate(workspace, template.id),
      templateWorkspace,
    )
    if (nextWorkspace === templateWorkspace || !commitTemplateWorkspace(nextWorkspace)) {
      return false
    }

    if (editingTemplate && deletedIds.has(editingTemplate.id)) {
      setEditingTemplate(null)
    }

    if (bridgedTemplate && deletedIds.has(bridgedTemplate.id)) {
      setBridgedTemplate(null)
    }

    if (deletingEffectiveTemplate) {
      selectionReadSequenceRef.current += 1
      setSnapshot(null)
      setIsLoading(!isChromeExtension)
    }

    const notice =
      templatesToDelete.length === 1
        ? `已删除自定义模板「${templatesToDelete[0].name}」。`
        : `已删除 ${templatesToDelete.length} 个模板：${templatesToDelete.map((template) => template.name).join('、')}。`
    setTemplateNotice(notice)
    addDiagnosticEvent('info', notice)
    return true
  }

  function requestBulkDeleteTemplates(templateIds: string[]) {
    if (templateImportInFlightRef.current) {
      return
    }
    const selected = templateIds
      .map((id) => templateWorkspace.customTemplates.find((current) => current.id === id))
      .filter((template): template is PrintTemplate => Boolean(template && !template.isBuiltIn))
    if (selected.length) {
      setPendingBulkDelete(selected)
    }
  }

  function confirmBulkDelete() {
    if (!pendingBulkDelete || !handleDeleteTemplates(pendingBulkDelete.map((template) => template.id))) {
      return
    }
    setPendingBulkDelete(null)
    setBulkDeleteDoneSignal((value) => value + 1)
  }

  function requestDeleteTemplate(template: PrintTemplate, trigger: HTMLButtonElement) {
    if (templateImportInFlightRef.current) {
      return
    }
    if (template.isBuiltIn) {
      setMessage('系统测试模板不能删除；可以复制后修改自己的副本。')
      return
    }

    deleteTemplateTriggerRef.current = trigger
    setPendingDeleteTemplate(template)
  }

  function confirmTemplateDelete() {
    if (!pendingDeleteTemplate || !handleDeleteTemplate(pendingDeleteTemplate.id)) {
      return
    }

    setPendingDeleteTemplate(null)
    window.setTimeout(() => {
      const nextFocusTarget =
        document.querySelector<HTMLButtonElement>('.template-nav-item-active') ??
        document.querySelector<HTMLButtonElement>(
          '.template-row-active .template-row-actions button:not(:disabled)',
        ) ??
        document.querySelector<HTMLButtonElement>('[data-template-delete-focus-fallback]') ??
        document.querySelector<HTMLButtonElement>('.sidebar-create-button')
      nextFocusTarget?.focus()
    }, 0)
  }

  async function handleLocalizeTemplateImages(files: File[]) {
    const current = templateWorkspaceRef.current ?? templateWorkspace
    const pendingUrls = Array.from(
      new Set(current.customTemplates.flatMap((template) => listOriginalStaticImages(template).map((item) => item.url))),
    )
    const imageIdOf = (url: string) => url.split('/').pop() ?? url
    const fileByUrl = new Map<string, File>()
    pendingUrls.forEach((url) => {
      const match = files.find((file) => file.name.includes(imageIdOf(url)))
      if (match) fileByUrl.set(url, match)
    })
    if (!fileByUrl.size && files.length === 1 && pendingUrls.length === 1) {
      fileByUrl.set(pendingUrls[0], files[0])
    }
    if (!fileByUrl.size) {
      setMessage('没有匹配到需要的图片。请选择文件名里带图片编号的印章文件（例如 合同专用章_JNszf4….png）。')
      return
    }

    try {
      const assetByUrl = new Map<string, TemplateStaticImageAsset>()
      for (const [url, file] of fileByUrl) {
        assetByUrl.set(url, await prepareStaticTemplateImage(file))
      }
      let replaced = 0
      const customTemplates = current.customTemplates.map((template) => {
        let next = template
        for (const { designId, url } of listOriginalStaticImages(template)) {
          const asset = assetByUrl.get(url)
          if (asset) {
            next = updateStaticTemplateImage(next, designId, asset)
            replaced += 1
          }
        }
        return next
      })
      if (commitTemplateWorkspace({ ...current, customTemplates })) {
        const remaining = pendingUrls.length - assetByUrl.size
        setTemplateNotice(
          `已把 ${assetByUrl.size} 张印章/Logo 保存进模板（共替换 ${replaced} 处），不再依赖原版插件的服务器。${remaining ? `还有 ${remaining} 张没匹配到。` : ''}`,
        )
        addDiagnosticEvent('info', '模板图片已保存进模板。', `图片 ${assetByUrl.size} 张，替换 ${replaced} 处。`)
      }
    } catch (error) {
      setMessage(error instanceof Error ? `图片保存失败：${error.message}` : '图片保存失败。')
    }
  }

  function handleBackupTemplates() {
    const workspace = templateWorkspaceRef.current ?? templateWorkspace
    const serialized = JSON.stringify(
      { kind: 'feishu-print-template-backup', version: 1, ...JSON.parse(serializeTemplateWorkspace(workspace)) },
      null,
      1,
    )
    const blob = new Blob([serialized], { type: 'application/json' })
    const url = URL.createObjectURL(blob)
    const anchor = document.createElement('a')
    const stamp = new Date().toISOString().slice(0, 10).replaceAll('-', '')
    anchor.href = url
    anchor.download = `飞书打印模板备份-${stamp}.json`
    document.body.appendChild(anchor)
    anchor.click()
    anchor.remove()
    window.setTimeout(() => URL.revokeObjectURL(url), 2000)
    setTemplateNotice(`已下载 ${workspace.customTemplates.length} 个模板的备份文件。`)
  }

  async function handleRestoreBackup(file: File) {
    try {
      const text = await file.text()
      const parsed = JSON.parse(text) as { kind?: string; customTemplates?: unknown }
      if (parsed.kind !== 'feishu-print-template-backup' || !Array.isArray(parsed.customTemplates)) {
        throw new Error('这不是本插件导出的模板备份文件。')
      }
      const restored = loadTemplateWorkspace(text)
      const current = templateWorkspaceRef.current ?? templateWorkspace
      const existingIds = new Set(current.customTemplates.map((template) => template.id))
      // 恢复的模板记为「刚刚修改」，这样别的电脑上的删除记录不会再把它们删掉。
      const restoredAt = new Date().toISOString()
      const added = restored.customTemplates
        .filter((template) => !existingIds.has(template.id))
        .map((template) => ({ ...template, updatedAt: restoredAt }))
      if (!added.length) {
        setTemplateNotice('备份里的模板都已经存在，没有新增。')
        return
      }
      dataSourceRepairStartedRef.current = false
      if (commitTemplateWorkspace(clearDeletedTemplates({ ...current, customTemplates: [...current.customTemplates, ...added] }, added.map((template) => template.id)))) {
        setTemplateNotice(`已从备份恢复 ${added.length} 个模板。`)
      }
    } catch (error) {
      const nextMessage = error instanceof Error ? error.message : '备份文件读取失败。'
      setMessage(`恢复失败：${nextMessage}`)
    }
  }

  async function handleImportTemplateFiles(files: File[]) {
    if (!files.length || templateImportInFlightRef.current) {
      return
    }

    setActivePanel('templates')
    setOpenToolbarMenu(null)
    setMessage(null)
    if (window.matchMedia('(max-width: 859px)').matches) {
      setIsControlPanelCollapsed(true)
    }

    if (files.length > MAX_TEMPLATE_IMPORT_FILES) {
      const nextMessage = `一次最多导入 ${MAX_TEMPLATE_IMPORT_FILES} 个模板，请分批选择。`
      setTemplateImportNotice({ tone: 'error', message: nextMessage })
      addDiagnosticEvent('error', '批量模板导入未开始。', nextMessage)
      focusTemplateImportFeedback()
      return
    }

    const totalBytes = files.reduce((total, file) => total + file.size, 0)
    if (totalBytes > MAX_TEMPLATE_IMPORT_TOTAL_BYTES) {
      const nextMessage = '本批模板文件合计不能超过 4 MB，请分批导入。'
      setTemplateImportNotice({ tone: 'error', message: nextMessage })
      addDiagnosticEvent('error', '批量模板导入未开始。', nextMessage)
      focusTemplateImportFeedback()
      return
    }

    templateImportInFlightRef.current = true
    setIsTemplateImporting(true)
    setTemplateImportProgress({ completed: 0, currentFileName: files[0]?.name ?? '', total: files.length })
    setTemplateImportNotice({
      tone: 'info',
      message: `正在导入 ${files.length} 个模板，请不要关闭插件。`,
    })
    focusTemplateImportFeedback()

    const parsedEntries: { fileName: string; template: PrintTemplate }[] = []
    const failedDetails: TemplateImportDetail[] = []
    let workingSchema = trustedDataSourceSchema

    try {
      for (const [index, file] of files.entries()) {
        setTemplateImportProgress({
          completed: index,
          currentFileName: file.name,
          total: files.length,
        })

        try {
          if (!/\.(txt|json)$/i.test(file.name)) {
            throw new Error('请选择旧版导出的 .txt 或 .json 模板文件。')
          }
          if (file.size === 0) {
            throw new Error('模板文件是空的。')
          }
          if (file.size > MAX_TEMPLATE_FILE_SIZE_BYTES) {
            throw new Error('单个模板文件不能超过 2 MB。')
          }

          const rawText = await file.text()
          const parsedTemplate = importTemplateFromText(file.name, rawText)
          const located = await locateOfficialDataSource(parsedTemplate, workingSchema)
          workingSchema = located.schema
          const importedTemplate = suggestImportedTemplateBindings(
            parsedTemplate,
            workingSchema,
            located.match?.mainTableName,
          )
          parsedEntries.push({
            fileName: file.name,
            template: importedTemplate,
          })
        } catch (error) {
          failedDetails.push({
            fileName: file.name,
            status: 'error',
            message:
              error instanceof Error
                ? error.message
                : '无法读取这个模板文件，请确认它来自旧版模板导出。',
          })
        }

        setTemplateImportProgress({
          completed: index + 1,
          currentFileName: file.name,
          total: files.length,
        })
      }

      if (!parsedEntries.length) {
        const nextMessage = `没有导入模板，${failedDetails.length} 个文件均未通过检查。`
        setTemplateImportNotice({ tone: 'error', message: nextMessage, details: failedDetails })
        setMessage(nextMessage)
        addDiagnosticEvent('error', '批量模板导入全部失败。', nextMessage)
        return
      }

      if (workingSchema && workingSchema !== trustedDataSourceSchema) {
        setDataSourceSchema(workingSchema)
      }
      const currentWorkspace = templateWorkspaceRef.current ?? templateWorkspace
      const plannedImport = appendImportedTemplates(
        currentWorkspace,
        parsedEntries.map((entry) => entry.template),
      )
      if (!commitTemplateWorkspace(plannedImport.workspace)) {
        const nextMessage = '模板已经读取，但浏览器本地存储失败，本批一个也没有保存。'
        setTemplateImportNotice({
          tone: 'error',
          message: nextMessage,
          details: [
            ...parsedEntries.map((entry) => ({
              fileName: entry.fileName,
              status: 'error' as const,
              message: '本批未保存。',
            })),
            ...failedDetails,
          ],
        })
        return
      }

      const successDetails: TemplateImportDetail[] = plannedImport.importedTemplates.map(
        (template, index) => {
          const pendingImageCount = getMissingStaticTemplateImageCount(template)
          return {
            fileName: parsedEntries[index]?.fileName ?? template.sourceFile ?? template.name,
            status: 'success',
            message:
              template.status === 'ready'
                ? `已导入并自动匹配“${template.name}”，可以直接使用。`
                : `已保存为草稿“${template.name}”。${pendingImageCount ? `有 ${pendingImageCount} 张固定图片需要手动上传。` : '请检查数据源。'}`,
          }
        },
      )
      const successCount = successDetails.length
      const failedCount = failedDetails.length
      const readyCount = plannedImport.importedTemplates.filter(
        (template) => template.status === 'ready',
      ).length
      const draftCount = successCount - readyCount
      const importedStateSummary = [
        readyCount ? `${readyCount} 个可直接使用` : '',
        draftCount ? `${draftCount} 个需继续设置` : '',
      ]
        .filter(Boolean)
        .join('，')
      const nextMessage = failedCount
        ? `已处理 ${files.length} 个模板：成功 ${successCount} 个，失败 ${failedCount} 个；${importedStateSummary}。`
        : `已导入 ${successCount} 个模板：${importedStateSummary}。`
      setTemplateImportNotice({
        tone: failedCount ? 'warning' : 'success',
        message: nextMessage,
        details: [...successDetails, ...failedDetails],
      })
      setTemplateNotice(`已把 ${successCount} 个模板加入“我的模板”。`)
      addDiagnosticEvent(
        failedCount ? 'warning' : 'info',
        '批量模板导入完成。',
        `成功 ${successCount} 个，失败 ${failedCount} 个。`,
      )
    } finally {
      templateImportInFlightRef.current = false
      setIsTemplateImporting(false)
      setTemplateImportProgress(null)
      focusTemplateImportFeedback()
    }
  }

  async function handleImportDataFile(file: File) {
    setIsLoading(true)
    setMessage(null)

    try {
      const result = await importDataFile(file)
      setSnapshot(result.snapshot)
      setDataSourceSchema(result.schema)
      setActivePanel('print')
      const itemCount = result.snapshot.payload.documents.reduce(
        (total, document) => total + document.items.length,
        0,
      )
      const successMessage = `已导入 ${result.snapshot.payload.documents.length} 条单据、${itemCount} 行明细；数据只保留在当前页面。`
      setMessage(successMessage)
      addDiagnosticEvent('info', successMessage, `文件：${file.name}`)
    } catch (error) {
      const nextMessage = error instanceof Error ? error.message : '单据数据解析失败。'
      setMessage(`导入失败：${nextMessage}`)
      addDiagnosticEvent('error', '单据数据导入失败。', formatUnknownError(error))
    } finally {
      setIsLoading(false)
    }
  }

  function handleLoadDemoData() {
    const demoSnapshot = getMockPiSnapshot()
    setSnapshot(demoSnapshot)
    setDataSourceSchema(getMockDataSourceSchema())
    setActivePanel('print')
    setMessage('已恢复虚构示例数据。')
    addDiagnosticEvent('info', '已恢复虚构示例数据。')
  }

  if (isDesignerMode && editingTemplate) {
    return (
      <TemplateDesigner
        dataSourceSchema={trustedDataSourceSchema}
        isDataPrintAllowed={
          !isLoading &&
          !isSelectionReloadPending &&
          !requiresTemplateSelection &&
          !snapshot?.issues.some((issue) => issue.severity === 'blocker')
        }
        isTemplateActive={editingTemplate.id === activeTemplate.id && isTemplateReadyToUse(editingTemplate)}
        onCancel={() => setEditingTemplate(null)}
        onSave={(template) => void handleSaveTemplate(template)}
        pdfStatus={pdfStatus}
        snapshot={snapshot}
        saveError={templateSaveError}
        template={editingTemplate}
      />
    )
  }

  const appShellClassName = [
    'app-shell',
    isChromeExtension ? 'app-shell-chrome' : '',
    isControlPanelCollapsed ? 'app-shell-panel-collapsed' : '',
  ]
    .filter(Boolean)
    .join(' ')

  return (
    <div className={appShellClassName}>
      {!isControlPanelCollapsed ? (
        <TemplateSidebar
          activePanel={activePanel}
          activeTemplateId={activeTemplate.id}
          isTemplateImporting={isTemplateImporting}
          onCollapse={() => setIsControlPanelCollapsed(true)}
          onDeleteTemplate={requestDeleteTemplate}
          onBulkDeleteTemplates={requestBulkDeleteTemplates}
          bulkDeleteDoneSignal={bulkDeleteDoneSignal}
          onImportTemplateFiles={(files) => void handleImportTemplateFiles(files)}
          onNewTemplate={handleNewTemplate}
          onSearchChange={setTemplateSearch}
          onUseTemplate={handleUseTemplate}
          onBackupTemplates={handleBackupTemplates}
          onLocalizeImages={(files) => void handleLocalizeTemplateImages(files)}
          pendingRemoteImageCount={pendingRemoteImageCount}
          onRestoreBackup={(file) => void handleRestoreBackup(file)}
          search={templateSearch}
          storageLabel={`${HOST_STORAGE_LABELS[hostStorageState]} · 版本 ${String(import.meta.env.VITE_BUILD_LABEL ?? '开发版')}`}
          storageTone={
            hostStorageState === 'error' || hostStorageState === 'unavailable'
              ? 'warn'
              : hostStorageState === 'saving' || hostStorageState === 'checking'
                ? 'busy'
                : 'ok'
          }
          templates={templates}
        />
      ) : null}

      <main className="preview-shell">
        {isChromeExtension ? (
          <input
            accept=".csv,.tsv,.json,text/csv,application/json"
            className="visually-hidden"
            id="local-data-upload"
            type="file"
            onChange={(event) => {
              const file = event.target.files?.[0]
              if (file) {
                void handleImportDataFile(file)
              }
              event.currentTarget.value = ''
            }}
          />
        ) : null}
        {isControlPanelCollapsed ? (
          <button
            className="preview-sidebar-reveal"
            onClick={() => setIsControlPanelCollapsed(false)}
            type="button"
          >
            显示模板
          </button>
        ) : null}
        <header className="app-tabs" aria-label="插件导航">
          <button
            className={activePanel === 'print' ? 'app-tab app-tab-active' : 'app-tab'}
            disabled={isTemplateImporting}
            onClick={() => setActivePanel('print')}
            type="button"
          >
            排版打印
          </button>
          <button
            className={activePanel === 'templates' ? 'app-tab app-tab-active' : 'app-tab'}
            data-template-delete-focus-fallback
            disabled={isTemplateImporting}
            onClick={() => setActivePanel('templates')}
            type="button"
          >
            模板管理
          </button>
        </header>

        <header className="preview-toolbar">
          <div className="preview-template-title">
            <div className="template-title-line">
              <StatusChip label="记录" />
              <h2>{previewTemplate.name}</h2>
              <span>A4 / 纵向</span>
              <button
                className="text-link-button"
                disabled={isTemplateImporting}
                onClick={() => handleEditTemplate(activeTemplate)}
                type="button"
              >
                修改
              </button>
            </div>
            {isChromeExtension ? (
              <div className="preview-data-links">
                <button
                  className="batch-link"
                  disabled={isLoading || isTemplateImporting}
                  onClick={() => void loadCurrentSelection()}
                  type="button"
                >
                  读取飞书勾选数据
                </button>
                <label className="batch-link batch-link-label" htmlFor="local-data-upload">
                  导入 CSV / JSON
                </label>
              </div>
            ) : isDemoMode ? (
              <p className="demo-mode-note" role="status">
                演示页使用固定虚构记录；选择真实记录请从飞书 Base 内打开正式插件。
              </p>
            ) : (
              <button
                className="batch-link"
                onClick={() => void handlePickRecords()}
                disabled={!canPickRecords}
                title={wrongTableIssue?.message}
                type="button"
              >
                {wrongTableIssue
                  ? `切换到 ${activeTemplate.mainTableName} 并选择记录`
                  : snapshot?.selectedRecordIds.length
                    ? '重新选择记录'
                    : '选择要打印的记录'}
              </button>
            )}
          </div>

          <div className="preview-toolbar-actions">
            {isChromeExtension ? (
              <>
                <button
                  className="toolbar-button"
                  disabled={isLoading || isTemplateImporting}
                  onClick={() => void loadCurrentSelection()}
                  type="button"
                >
                  {isLoading ? '读取中' : '同步飞书'}
                </button>
                <label className="toolbar-button toolbar-button-import" htmlFor="local-data-upload">
                  导入数据
                </label>
              </>
            ) : null}
            <div className="more-menu-wrap more-menu-wrap-start" ref={moreMenuWrapRef}>
              <button
                aria-controls="preview-more-menu"
                aria-expanded={openToolbarMenu === 'more'}
                aria-haspopup="menu"
                className="toolbar-button"
                disabled={Boolean(busyAction) || isTemplateImporting}
                onClick={() => setOpenToolbarMenu((current) => (current === 'more' ? null : 'more'))}
                onKeyDown={(event) => handleToolbarTriggerKeyDown(event, 'more')}
                ref={moreMenuTriggerRef}
                type="button"
              >
                更多
              </button>
              {openToolbarMenu === 'more' ? (
                <div
                  aria-label="更多操作"
                  className="more-menu"
                  id="preview-more-menu"
                  onKeyDown={(event) => handleToolbarMenuKeyDown(event, 'more')}
                  role="menu"
                >
                  {isChromeExtension ? (
                    <>
                      <button
                        disabled={isLoading}
                        onClick={() => {
                          setOpenToolbarMenu(null)
                          void loadCurrentSelection()
                        }}
                        role="menuitem"
                        type="button"
                      >
                        读取飞书勾选数据
                      </button>
                      <button
                        onClick={() => {
                          setOpenToolbarMenu(null)
                          document.getElementById('local-data-upload')?.click()
                        }}
                        role="menuitem"
                        type="button"
                      >
                        导入 CSV / JSON
                      </button>
                      <button
                        onClick={() => {
                          setOpenToolbarMenu(null)
                          handleLoadDemoData()
                        }}
                        role="menuitem"
                        type="button"
                      >
                        载入虚构示例
                      </button>
                    </>
                  ) : (
                    isDemoMode ? (
                      <button disabled role="menuitem" type="button">
                        演示记录已固定
                      </button>
                    ) : (
                      <button
                        disabled={!canPickRecords}
                        onClick={() => {
                          setOpenToolbarMenu(null)
                          void handlePickRecords()
                        }}
                        role="menuitem"
                        type="button"
                      >
                        选择要打印的记录
                      </button>
                    )
                  )}
                  <button onClick={() => handleEditTemplate(activeTemplate)} role="menuitem" type="button">
                    排版设置
                  </button>
                  <button onClick={() => handleCopyTemplate(activeTemplate)} role="menuitem" type="button">
                    复制排版
                  </button>
                  {!isChromeExtension ? (
                    <button
                      onClick={() => {
                        setOpenToolbarMenu(null)
                        void loadCurrentSelection()
                      }}
                      role="menuitem"
                      type="button"
                    >
                      刷新数据
                    </button>
                  ) : null}
                  <button
                    onClick={() => {
                      setShowDiagnostics((current) => !current)
                      setOpenToolbarMenu(null)
                    }}
                    role="menuitem"
                    type="button"
                  >
                    {showDiagnostics ? '收起诊断' : '打开诊断'}
                  </button>
                  <button
                    onClick={() => {
                      setIsControlPanelCollapsed((current) => !current)
                      setOpenToolbarMenu(null)
                    }}
                    role="menuitem"
                    type="button"
                  >
                    {isControlPanelCollapsed ? '显示模板栏' : '收起模板栏'}
                  </button>
                </div>
              ) : null}
            </div>
            <button
              className="toolbar-button"
              disabled={Boolean(busyAction) || isTemplateImporting}
              onClick={() => handleEditTemplate(activeTemplate)}
              type="button"
            >
              编辑
            </button>
            {!isChromeExtension ? (
              <div className="more-menu-wrap export-menu-wrap" ref={exportMenuWrapRef}>
                <button
                  aria-busy={busyAction === 'export-pdf' || busyAction === 'export-image' || busyAction === 'export-word' || busyAction === 'export-excel'}
                  aria-controls="preview-export-menu"
                  aria-expanded={openToolbarMenu === 'export'}
                  aria-haspopup="menu"
                  className="toolbar-button"
                  disabled={!canRenderPdf}
                  onClick={() => setOpenToolbarMenu((current) => (current === 'export' ? null : 'export'))}
                  onKeyDown={(event) => handleToolbarTriggerKeyDown(event, 'export')}
                  ref={exportMenuTriggerRef}
                type="button"
              >
                  {busyAction === 'export-pdf' || busyAction === 'export-image' || busyAction === 'export-word' || busyAction === 'export-excel' ? '导出中…' : '导出'}
                </button>
                {openToolbarMenu === 'export' ? (
                  <div
                    aria-label="导出格式"
                    className="more-menu export-menu"
                    id="preview-export-menu"
                    onKeyDown={(event) => handleToolbarMenuKeyDown(event, 'export')}
                    role="menu"
                  >
                    <button onClick={() => void handleExportPdf()} role="menuitem" type="button">
                      <strong>导出 PDF</strong>
                      <span>文字可选中、可复制，适合发送和归档</span>
                    </button>
                    <button onClick={() => void handleExportWord()} role="menuitem" type="button">
                      <strong>导出 Word</strong>
                      <span>版式同打印，内容可直接修改（.docx）</span>
                    </button>
                    <button onClick={() => void handleExportExcel()} role="menuitem" type="button">
                      <strong>导出 Excel</strong>
                      <span>Excel 版式，明细可计算，合计用公式（.xlsx）</span>
                    </button>
                    <button onClick={() => void handleExportLongImage()} role="menuitem" type="button">
                      <strong>导出长图</strong>
                      <span>保存为 PNG 图片</span>
                    </button>
                  </div>
                ) : null}
              </div>
            ) : null}
            <button
              className="toolbar-button toolbar-button-primary"
              onClick={() => void handlePrint()}
              disabled={!canRenderPdf}
              title="打开系统打印对话框"
              type="button"
            >
              {busyAction === 'print' ? '准备打印…' : '打印'}
            </button>
          </div>
        </header>

        <PrinterBar
          onChange={updatePrinterSettings}
          onToggle={() => setShowPrinterEditor((current) => !current)}
          open={showPrinterEditor}
          ownerNames={snapshot?.payload.documents.map((document) => document.ownerName ?? '') ?? []}
          settings={printerSettings}
        />

        <section className="workbench-status">
          <span>{getDataSourceLabel(snapshot?.context.source)}</span>
          <span>{pdfStatusLabel(pdfStatus)}</span>
          <span>{DOCUMENT_KIND_LABELS[activeTemplate.documentKind]}</span>
          <span>当前表：{snapshot?.context.mainTableName || '尚未读取'}</span>
          <span>模板需要：{activeTemplate.mainTableName || '尚未设置'}</span>
          <span>
            {isLoading || isSelectionReloadPending
              ? '正在读取当前选择…'
              : templateDataSourceIssue
                ? '数据源待确认'
                : wrongTableIssue
                  ? '当前表不匹配'
                  : noRecordsIssue
                    ? '尚未选择记录'
                    : snapshot
                      ? `已勾选：${snapshot.selectedRecordIds.length} 条`
                      : '尚未读取'}
          </span>
          <strong>{currentInvoiceNo}</strong>
          <span>{snapshot?.payload.documents.length ?? 0} 条单据</span>
          <span>{currentItemCount} 行明细</span>
          {message ? (
            <button className="status-message-button" onClick={() => setShowDiagnostics(true)} type="button">
              有提示
            </button>
          ) : null}
          {warnings.length ? (
            <button className="status-message-button" onClick={() => setShowDiagnostics(true)} type="button">
              {warnings.length} 条提醒
            </button>
          ) : null}
          {blockers.length ? <span className="status-blocker">{blockers.length} 个阻断项</span> : null}
        </section>

        {blockers.length || showDiagnostics ? (
          <section className="workbench-drawer">
            {message && showDiagnostics ? (
              <section className="alert-banner" role="alert">
                <strong>当前提示</strong>
                <p>{message}</p>
              </section>
            ) : null}
            {blockers.length ? (
              <IssuePanel title="阻断项" issues={blockers} emptyText="当前单据可以生成 PDF。" />
            ) : null}
            {warnings.length && showDiagnostics ? (
              <IssuePanel title="提醒" issues={warnings} emptyText="没有额外提醒。" />
            ) : null}
            {showDiagnostics ? (
              <DiagnosticsPanel
                dataSourceSchema={dataSourceSchema}
                events={diagnosticEvents}
                pdfStatus={pdfStatus}
                runtimeInfo={runtimeInfo}
                snapshot={snapshot}
              />
            ) : null}
          </section>
        ) : null}

        {activePanel === 'templates' ? (
          <section className="template-management-stage">
            <TemplateConsole
              activeTemplateId={activeTemplate.id}
              editingTemplate={editingTemplate}
              isTemplateImporting={isTemplateImporting}
              onCancelEdit={() => setEditingTemplate(null)}
              onCopyTemplate={handleCopyTemplate}
              onDeleteTemplate={requestDeleteTemplate}
              onEditTemplate={handleEditTemplate}
              onImportTemplateFiles={(files) => void handleImportTemplateFiles(files)}
              onNewTemplate={handleNewTemplate}
              onSaveTemplate={handleSaveTemplate}
              onUseTemplate={handleUseTemplate}
              templateImportNotice={templateImportNotice}
              templateImportProgress={templateImportProgress}
              templates={templates}
              dataSourceSchema={trustedDataSourceSchema}
            />
          </section>
        ) : isLoading ? (
          <section className="empty-stage">
            <div className="loading-ring" />
            <p>正在读取当前单据。</p>
          </section>
        ) : previewHtml ? (
          <iframe className="invoice-preview-frame" sandbox="" title="单据打印预览" srcDoc={previewHtml} />
        ) : (
          <section className="empty-stage">
            <p>
              {templateDataSourceIssue
                ? '排版样式已经导入，还需要设置数据源。'
                : wrongTableIssue
                  ? '当前打开的数据表与模板不一致。'
                  : noRecordsIssue
                    ? '模板已经准备好，还没有选择记录。'
                    : isChromeExtension
                      ? '尚未收到飞书勾选数据。'
                      : '没有可预览的单据。'}
            </p>
            <p className="muted-text">
              {templateDataSourceIssue
                ? '请点上方“修改”，选择主表、明细表和关联字段后保存。'
                : wrongTableIssue
                  ? wrongTableIssue.message
                  : noRecordsIssue
                    ? '请在表格每行最左侧勾选记录，或点击上方“选择要打印的记录”。'
                    : isChromeExtension
                      ? '请保持飞书里的同名插件打开并勾选记录，再点击“同步飞书”。'
                      : '请选择可打印模板和记录。'}
            </p>
          </section>
        )}
      </main>
      {pendingDeleteTemplate ? (
        <TemplateDeleteDialog
          onCancel={cancelTemplateDelete}
          onConfirm={confirmTemplateDelete}
          templates={[pendingDeleteTemplate]}
        />
      ) : null}
      {pendingBulkDelete ? (
        <TemplateDeleteDialog
          onCancel={() => setPendingBulkDelete(null)}
          onConfirm={confirmBulkDelete}
          templates={pendingBulkDelete}
        />
      ) : null}
      {templateNotice ? (
        <div aria-live="polite" className="template-action-toast" role="status">
          <span>{templateNotice}</span>
          <button aria-label="关闭提示" onClick={() => setTemplateNotice(null)} type="button">
            ×
          </button>
        </div>
      ) : null}
    </div>
  )
}

function getEnabledMenuItems(root: ParentNode | null): HTMLElement[] {
  return root ? Array.from(root.querySelectorAll<HTMLElement>('[role="menuitem"]:not([disabled])')) : []
}

function getOutputActionLabel(action: OutputAction): string {
  if (action === 'export-pdf') {
    return 'PDF 导出'
  }
  if (action === 'export-image') {
    return '长图导出'
  }
  if (action === 'export-word') {
    return 'Word 导出'
  }
  if (action === 'export-excel') {
    return 'Excel 导出'
  }
  return '打印'
}

function PrinterBar({
  settings,
  ownerNames,
  onChange,
  open,
  onToggle,
}: {
  settings: PrinterSettings
  ownerNames: string[]
  onChange: (next: PrinterSettings) => void
  open: boolean
  onToggle: () => void
}) {
  const firstOwner = ownerNames.find(Boolean) ?? ''
  const resolved = resolvePrinterProfile(settings, firstOwner)
  const status = settings.selectedId
    ? `手动指定：${resolved?.name ?? ''}`
    : resolved
      ? `按负责人「${firstOwner}」自动选择：${resolved.name}`
      : firstOwner
        ? `负责人「${firstOwner}」没有对应的打印人员，表头保持模板原样`
        : '未读到负责人，表头保持模板原样'

  return (
    <section className="printer-bar">
      <label className="printer-bar-select">
        <span>打印人员</span>
        <select
          onChange={(event) => onChange({ ...settings, selectedId: event.target.value })}
          value={settings.selectedId}
        >
          <option value="">自动（按负责人）</option>
          {settings.profiles.map((profile) => (
            <option key={profile.id} value={profile.id}>
              {profile.name || '未命名'}
            </option>
          ))}
        </select>
      </label>
      <span className="printer-bar-status">
        {status}
        {resolved ? ` · ${resolved.phone} · ${resolved.email}` : ''}
        {resolved && !isPhoneUsable(resolved.phone) ? (
          <strong style={{ color: '#d4380d' }}>{` · 电话不是完整的 11 位手机号，表头电话不会替换，请在「管理打印人员」里改正`}</strong>
        ) : null}
      </span>
      {!settings.selectedId && !resolved && firstOwner && settings.profiles.length ? (
        <label className="printer-bar-select">
          <span>以后「{firstOwner}」的单据用</span>
          <select
            onChange={(event) => {
              const id = event.target.value
              if (!id) return
              onChange({
                ...settings,
                profiles: settings.profiles.map((profile) =>
                  profile.id === id
                    ? {
                        ...profile,
                        ownerNames: [profile.ownerNames.trim(), firstOwner].filter(Boolean).join('，'),
                      }
                    : profile,
                ),
              })
            }}
            value=""
          >
            <option value="">选择打印人员…</option>
            {settings.profiles.map((profile) => (
              <option key={profile.id} value={profile.id}>
                {profile.name || '未命名'}
              </option>
            ))}
          </select>
        </label>
      ) : null}
      <button className="batch-link" onClick={onToggle} type="button">
        {open ? '收起' : '管理打印人员'}
      </button>
      {open ? (
        <PrinterEditor
          currentOwner={firstOwner}
          onChange={onChange}
          onClose={onToggle}
          settings={settings}
        />
      ) : null}
    </section>
  )
}

function PrinterEditor({
  settings,
  currentOwner,
  onChange,
  onClose,
}: {
  settings: PrinterSettings
  currentOwner: string
  onChange: (next: PrinterSettings) => void
  onClose: () => void
}) {
  const [draft, setDraft] = useState<PrinterProfile[]>(settings.profiles)
  const updateDraft = (index: number, key: keyof PrinterProfile, value: string) => {
    setDraft((current) => current.map((profile, i) => (i === index ? { ...profile, [key]: value } : profile)))
  }

  return (
    <div className="printer-editor">
      <div className="printer-editor-row printer-editor-head">
        <span>名字</span>
        <span>对应负责人（多个用逗号）</span>
        <span>电话</span>
        <span>邮箱</span>
        <span />
      </div>
      {draft.map((profile, index) => (
        <div className="printer-editor-row" key={profile.id}>
          <input onChange={(event) => updateDraft(index, 'name', event.target.value)} placeholder="名字" value={profile.name} />
          <input
            onChange={(event) => updateDraft(index, 'ownerNames', event.target.value)}
            placeholder={currentOwner ? `如：${currentOwner}` : '飞书里“负责人”的名字'}
            value={profile.ownerNames}
          />
          <input
            onChange={(event) => updateDraft(index, 'phone', event.target.value)}
            placeholder="+86-138..."
            style={isPhoneUsable(profile.phone) ? undefined : { borderColor: '#d4380d', color: '#d4380d' }}
            title={isPhoneUsable(profile.phone) ? undefined : '不是完整的 11 位手机号，表头电话不会替换'}
            value={profile.phone}
          />
          <input onChange={(event) => updateDraft(index, 'email', event.target.value)} placeholder="邮箱" value={profile.email} />
          <button
            className="batch-link"
            onClick={() => setDraft((current) => current.filter((_, i) => i !== index))}
            type="button"
          >
            删除
          </button>
        </div>
      ))}
      <div className="printer-editor-actions">
        <button
          className="toolbar-button"
          onClick={() =>
            setDraft((current) => [
              ...current,
              { id: `p${Date.now()}`, name: '', ownerNames: '', phone: '', email: '' },
            ])
          }
          type="button"
        >
          新增一位
        </button>
        <button
          className="toolbar-button toolbar-button-primary"
          onClick={() => {
            const selectedId = draft.some((profile) => profile.id === settings.selectedId) ? settings.selectedId : ''
            onChange({ profiles: draft, selectedId })
            onClose()
          }}
          type="button"
        >
          保存
        </button>
      </div>
      <p className="printer-editor-note">
        “对应负责人”要填飞书表格里“负责人”一栏显示的名字
        {currentOwner ? `（当前这条单据的负责人是「${currentOwner}」）` : ''}，填对了就会自动选人。
      </p>
      <p className="printer-editor-note">
        模板表头里写死的同事电话、邮箱会自动换成当前打印人员的；新模板也可以直接写 {'{{打印人员}}'}、{'{{打印人员电话}}'}、
        {'{{打印人员邮箱}}'}。
      </p>
    </div>
  )
}

function TemplateSidebar({
  activePanel,
  activeTemplateId,
  isTemplateImporting,
  onCollapse,
  onDeleteTemplate,
  onBulkDeleteTemplates,
  bulkDeleteDoneSignal,
  onImportTemplateFiles,
  onNewTemplate,
  onSearchChange,
  onUseTemplate,
  onBackupTemplates,
  onLocalizeImages,
  onRestoreBackup,
  pendingRemoteImageCount,
  search,
  storageLabel,
  storageTone,
  templates,
}: {
  activePanel: ActivePanel
  activeTemplateId: string
  isTemplateImporting: boolean
  onBackupTemplates: () => void
  onLocalizeImages: (files: File[]) => void
  onRestoreBackup: (file: File) => void
  pendingRemoteImageCount: number
  storageLabel: string
  storageTone: 'ok' | 'busy' | 'warn'

  onCollapse: () => void
  onDeleteTemplate: (template: PrintTemplate, trigger: HTMLButtonElement) => void
  onBulkDeleteTemplates: (templateIds: string[]) => void
  bulkDeleteDoneSignal: number
  onImportTemplateFiles: (files: File[]) => void
  onNewTemplate: () => void
  onSearchChange: (value: string) => void
  onUseTemplate: (templateId: string) => void
  search: string
  templates: PrintTemplate[]
}) {
  const sidebarUploadRef = useRef<HTMLInputElement>(null)
  const restoreUploadRef = useRef<HTMLInputElement>(null)
  const localizeUploadRef = useRef<HTMLInputElement>(null)
  const normalizedSearch = search.trim().toLocaleLowerCase()
  const visibleTemplates = normalizedSearch
    ? templates.filter((template) =>
        `${template.name} ${DOCUMENT_KIND_LABELS[template.documentKind]} ${template.mainTableName}`
          .toLocaleLowerCase()
          .includes(normalizedSearch),
      )
    : templates
  const visibleCustomTemplates = visibleTemplates.filter((template) => !template.isBuiltIn)
  const visibleBuiltInTemplates = visibleTemplates.filter((template) => template.isBuiltIn)

  // 多选模式：勾选多个模板后一次删除。
  const [isSelecting, setIsSelecting] = useState(false)
  const [selectedIds, setSelectedIds] = useState<Set<string>>(() => new Set())
  // 批量删除完成后退出多选（按 React 推荐的“渲染时比较上一次的值”写法，不用 effect）。
  const [seenBulkDeleteSignal, setSeenBulkDeleteSignal] = useState(bulkDeleteDoneSignal)
  if (seenBulkDeleteSignal !== bulkDeleteDoneSignal) {
    setSeenBulkDeleteSignal(bulkDeleteDoneSignal)
    setIsSelecting(false)
    setSelectedIds(new Set())
  }
  const existingIds = new Set(templates.map((template) => template.id))
  const selectedCount = Array.from(selectedIds).filter((id) => existingIds.has(id)).length
  const allVisibleSelected =
    visibleCustomTemplates.length > 0 && visibleCustomTemplates.every((template) => selectedIds.has(template.id))
  const toggleSelected = (templateId: string) =>
    setSelectedIds((current) => {
      const next = new Set(current)
      if (next.has(templateId)) next.delete(templateId)
      else next.add(templateId)
      return next
    })
  const exitSelecting = () => {
    setIsSelecting(false)
    setSelectedIds(new Set())
  }

  const renderSelectableRow = (template: PrintTemplate) => (
    <div className="template-nav-row" key={template.id}>
      <label
        className={
          selectedIds.has(template.id)
            ? 'template-nav-item template-nav-select template-nav-select-checked'
            : 'template-nav-item template-nav-select'
        }
        title={`${DOCUMENT_KIND_LABELS[template.documentKind]} · ${template.name}`}
      >
        <input
          checked={selectedIds.has(template.id)}
          disabled={isTemplateImporting}
          onChange={() => toggleSelected(template.id)}
          type="checkbox"
        />
        <span>{template.name}</span>
      </label>
    </div>
  )

  const renderTemplateRow = (template: PrintTemplate) => (
    <div className="template-nav-row" key={template.id}>
      <button
        className={
          template.id === activeTemplateId
            ? 'template-nav-item template-nav-item-active'
            : 'template-nav-item'
        }
        disabled={isTemplateImporting}
        onClick={() => onUseTemplate(template.id)}
        title={`${DOCUMENT_KIND_LABELS[template.documentKind]} · ${template.name}`}
        type="button"
      >
        <span className="template-nav-icon" aria-hidden="true" />
        <span>{template.name}</span>
      </button>
      {template.isBuiltIn ? (
        <span className="template-nav-protected" title="系统测试模板不可删除">
          示例
        </span>
      ) : (
        <button
          aria-label={`删除自定义模板：${template.name}`}
          className="template-nav-delete"
          disabled={isTemplateImporting}
          onClick={(event) => onDeleteTemplate(template, event.currentTarget)}
          title={`删除「${template.name}」`}
          type="button"
        >
          删除
        </button>
      )}
    </div>
  )

  return (
    <aside className="template-sidebar">
      <button
        aria-label="隐藏模板栏"
        className="template-sidebar-collapse"
        onClick={onCollapse}
        title="隐藏模板栏"
        type="button"
      >
        ‹
      </button>
      <div className="template-sidebar-search">
        <label className="visually-hidden" htmlFor="template-sidebar-search">
          搜索模板
        </label>
        <input
          id="template-sidebar-search"
          onChange={(event) => onSearchChange(event.target.value)}
          placeholder="搜索模板"
          value={search}
        />
      </div>

      <nav className="template-nav" aria-label="模板列表">
        <section className="template-nav-section">
          <div className="template-nav-heading">
            <span>我的模板</span>
            <small>{visibleCustomTemplates.length}</small>
            {visibleCustomTemplates.length ? (
              <button
                className="template-nav-select-toggle"
                disabled={isTemplateImporting}
                onClick={() => (isSelecting ? exitSelecting() : setIsSelecting(true))}
                title={isSelecting ? '退出多选' : '勾选多个模板，一次删除'}
                type="button"
              >
                {isSelecting ? '完成' : '多选'}
              </button>
            ) : null}
          </div>
          {isSelecting ? (
            <div className="template-bulk-bar" role="group" aria-label="批量操作">
              <span>已选 {selectedCount} 个</span>
              <button
                disabled={isTemplateImporting}
                onClick={() =>
                  setSelectedIds((current) => {
                    const next = new Set(current)
                    visibleCustomTemplates.forEach((template) =>
                      allVisibleSelected ? next.delete(template.id) : next.add(template.id),
                    )
                    return next
                  })
                }
                type="button"
              >
                {allVisibleSelected ? '全不选' : '全选'}
              </button>
              <button
                className="template-bulk-delete"
                disabled={isTemplateImporting || selectedCount === 0}
                onClick={() => onBulkDeleteTemplates(Array.from(selectedIds).filter((id) => existingIds.has(id)))}
                type="button"
              >
                删除所选
              </button>
            </div>
          ) : null}
          <div className="template-nav-list">
            {visibleCustomTemplates.length ? (
              visibleCustomTemplates.map(isSelecting ? renderSelectableRow : renderTemplateRow)
            ) : (
              <p className="template-nav-empty">
                {normalizedSearch ? '没有匹配的模板。' : '还没有自己的模板，请先导入。'}
              </p>
            )}
          </div>
        </section>

        <section className="template-nav-section template-nav-section-muted">
          <div className="template-nav-heading">
            <span>系统示例</span>
            <small>{visibleBuiltInTemplates.length}</small>
          </div>
          <div className="template-nav-list">
            {visibleBuiltInTemplates.length ? (
              visibleBuiltInTemplates.map(renderTemplateRow)
            ) : (
              <p className="template-nav-empty">没有匹配的系统示例。</p>
            )}
          </div>
        </section>
      </nav>

      <div className="template-sidebar-footer" role="group" aria-label="模板操作">
        <button
          aria-busy={isTemplateImporting}
          className="sidebar-import-button"
          disabled={isTemplateImporting}
          onClick={() => sidebarUploadRef.current?.click()}
          title="可一次导入多个旧版 .txt 或 .json 模板文件"
          type="button"
        >
          {isTemplateImporting ? '正在导入…' : '批量导入模板'}
        </button>
        <input
          accept=".txt,.json"
          disabled={isTemplateImporting}
          hidden
          multiple
          ref={sidebarUploadRef}
          type="file"
          onChange={(event) => {
            const files = Array.from(event.currentTarget.files ?? [])
            if (files.length) {
              onImportTemplateFiles(files)
            }
            event.currentTarget.value = ''
          }}
        />
        <button
          className={activePanel === 'templates' ? 'sidebar-create-button sidebar-create-button-muted' : 'sidebar-create-button'}
          disabled={isTemplateImporting}
          onClick={onNewTemplate}
          type="button"
        >
          + 新建空白模板
        </button>
        {pendingRemoteImageCount ? (
          <>
            <button
              className="template-localize-button"
              onClick={() => localizeUploadRef.current?.click()}
              title="印章/Logo 目前还从原版插件的服务器读取。选择印章原图后会保存进模板。"
              type="button"
            >
              保存印章到模板（还差 {pendingRemoteImageCount} 张）
            </button>
            <input
              accept="image/png,image/jpeg,image/webp"
              hidden
              multiple
              ref={localizeUploadRef}
              type="file"
              onChange={(event) => {
                const files = Array.from(event.currentTarget.files ?? [])
                if (files.length) {
                  onLocalizeImages(files)
                }
                event.currentTarget.value = ''
              }}
            />
          </>
        ) : null}
        <p className={`template-storage-status template-storage-${storageTone}`} role="status">
          {storageLabel}
        </p>
        <div className="template-backup-actions">
          <button className="template-backup-button" onClick={onBackupTemplates} type="button">
            备份模板
          </button>
          <button
            className="template-backup-button"
            onClick={() => restoreUploadRef.current?.click()}
            type="button"
          >
            从备份恢复
          </button>
          <input
            accept=".json"
            hidden
            ref={restoreUploadRef}
            type="file"
            onChange={(event) => {
              const file = event.currentTarget.files?.[0]
              if (file) {
                onRestoreBackup(file)
              }
              event.currentTarget.value = ''
            }}
          />
        </div>
      </div>
    </aside>
  )
}

function DiagnosticsPanel({
  dataSourceSchema,
  events,
  pdfStatus,
  runtimeInfo,
  snapshot,
}: {
  dataSourceSchema: DataSourceSchema | null
  events: DiagnosticEvent[]
  pdfStatus: PdfServiceStatus
  runtimeInfo: RuntimeInfo
  snapshot: PiSnapshot | null
}) {
  return (
    <section className="panel diagnostics-panel">
      <div className="panel-heading-row">
        <PanelTitle title="诊断信息" />
        <StatusChip label="运行记录" tone="cool" />
      </div>
      <dl className="meta-grid diagnostics-grid">
        <MetaItem label="页面地址" value={runtimeInfo.href} />
        <MetaItem label="协议" value={runtimeInfo.protocol} />
        <MetaItem label="安全上下文" value={runtimeInfo.secureContext ? '是' : '否'} />
        <MetaItem label="嵌入页面" value={runtimeInfo.inIframe ? '是' : '否'} />
        <MetaItem label="窗口大小" value={runtimeInfo.viewport} />
        <MetaItem label="语言" value={runtimeInfo.language} />
        <MetaItem label="打印方式" value={`${pdfStatusLabel(pdfStatus)} · ${getPrintRuntimeLabel()}`} />
        <MetaItem label="数据来源" value={snapshot?.context.source ?? '尚未读取'} />
        <MetaItem label="当前表" value={snapshot?.context.mainTableName ?? '尚未读取'} />
        <MetaItem label="当前视图" value={snapshot?.context.viewName ?? '尚未读取'} />
        <MetaItem label="单据数量" value={`${snapshot?.payload.documents.length ?? 0}`} />
        <MetaItem label="字段结构" value={dataSourceSchema ? `${dataSourceSchema.source} · ${dataSourceSchema.tables.length} 表` : '读取中'} />
      </dl>
      <div className="diagnostic-events">
        <p className="muted-text">以下是本次打开后的历史记录；当前状态请以上方提示为准。</p>
        {events.map((event) => (
          <article className={`diagnostic-event diagnostic-event-${event.level}`} key={event.id}>
            <div>
              <strong>{event.message}</strong>
              <time>{event.createdAt}</time>
            </div>
            {event.detail ? <p>{event.detail}</p> : null}
          </article>
        ))}
      </div>
      <details className="diagnostic-details">
        <summary>浏览器信息</summary>
        <p>{runtimeInfo.userAgent}</p>
      </details>
    </section>
  )
}

function IssuePanel({
  title,
  issues,
  emptyText,
}: {
  title: string
  issues: ValidationIssue[]
  emptyText: string
}) {
  return (
    <section className="panel">
      <PanelTitle title={title} />
      {issues.length ? (
        <div className="issue-list">
          {issues.map((issue) => (
            <div className={`issue-row issue-row-${issue.severity}`} key={`${issue.code}-${issue.message}`}>
              <span>{issue.severity === 'blocker' ? '需处理' : '提示'}</span>
              <p>{issue.recordId ? `${issue.message}（${issue.recordId}）` : issue.message}</p>
            </div>
          ))}
        </div>
      ) : (
        <p className="muted-text">{emptyText}</p>
      )}
    </section>
  )
}

function TemplateConsole({
  activeTemplateId,
  dataSourceSchema,
  editingTemplate,
  isTemplateImporting,
  onCancelEdit,
  onCopyTemplate,
  onDeleteTemplate,
  onEditTemplate,
  onImportTemplateFiles,
  onNewTemplate,
  onSaveTemplate,
  onUseTemplate,
  templateImportNotice,
  templateImportProgress,
  templates,
}: {
  activeTemplateId: string
  dataSourceSchema: DataSourceSchema | null
  editingTemplate: PrintTemplate | null
  isTemplateImporting: boolean
  onCancelEdit: () => void
  onCopyTemplate: (template: PrintTemplate) => void
  onDeleteTemplate: (template: PrintTemplate, trigger: HTMLButtonElement) => void
  onEditTemplate: (template: PrintTemplate) => void
  onImportTemplateFiles: (files: File[]) => void
  onNewTemplate: () => void
  onSaveTemplate: (template: PrintTemplate) => void
  onUseTemplate: (templateId: string) => void
  templateImportNotice: TemplateImportNotice | null
  templateImportProgress: TemplateImportProgress | null
  templates: PrintTemplate[]
}) {
  const templateUploadRef = useRef<HTMLInputElement>(null)
  const activeTemplate =
    templates.find((template) => template.id === activeTemplateId) ?? templates[0]
  const customTemplates = templates.filter((template) => !template.isBuiltIn)
  const orderedTemplates = [...customTemplates, ...templates.filter((template) => template.isBuiltIn)]

  return (
    <>
      <section className="panel template-manager-panel">
        <div className="panel-heading-row">
          <PanelTitle title="导入与管理模板" />
          <div className="header-actions">
            <button
              aria-busy={isTemplateImporting}
              className="small-button file-button"
              disabled={isTemplateImporting}
              onClick={() => templateUploadRef.current?.click()}
              type="button"
            >
              {isTemplateImporting ? '正在导入…' : '批量导入模板'}
            </button>
            <input
              accept=".txt,.json"
              disabled={isTemplateImporting}
              hidden
              multiple
              ref={templateUploadRef}
              type="file"
              onChange={(event) => {
                const files = Array.from(event.currentTarget.files ?? [])
                if (files.length) {
                  onImportTemplateFiles(files)
                }
                event.currentTarget.value = ''
              }}
            />
            <button className="small-button" disabled={isTemplateImporting} onClick={onNewTemplate} type="button">
              新建空白模板
            </button>
          </div>
        </div>
        <p className="hint-text">
          可一次选择多个旧版 .txt 或兼容 .json 模板。一次最多 20 个，单个最多 2 MB，合计最多 4 MB；文件只在当前浏览器读取。
        </p>
        <p className="hint-text">
          成功项会一次性保存为草稿，不切换当前打印模板。导入后逐个点“继续设置”，确认主表、明细表和关联字段。
        </p>
        {templateImportProgress ? (
          <div
            aria-atomic="true"
            aria-busy="true"
            aria-live="polite"
            className="template-import-progress"
            data-template-import-focus-target
            role="status"
            tabIndex={-1}
          >
            <strong>
              正在导入 {Math.min(templateImportProgress.completed + 1, templateImportProgress.total)}/
              {templateImportProgress.total}
            </strong>
            <progress max={templateImportProgress.total} value={templateImportProgress.completed} />
            <span>{templateImportProgress.currentFileName}</span>
          </div>
        ) : null}
        {templateImportNotice ? (
          <div
            className={`template-import-notice template-import-notice-${templateImportNotice.tone}`}
            data-template-import-focus-target
            role={templateImportNotice.tone === 'error' ? 'alert' : 'status'}
            tabIndex={-1}
          >
            <p>{templateImportNotice.message}</p>
            {templateImportNotice.details?.length ? (
              <details className="template-import-details">
                <summary>查看每个文件的结果</summary>
                <ul>
                  {templateImportNotice.details.map((detail, index) => (
                    <li
                      className={`template-import-detail template-import-detail-${detail.status}`}
                      key={`${detail.fileName}-${index}`}
                    >
                      <strong>{detail.fileName}</strong>
                      <span>{detail.status === 'success' ? '成功' : '失败'}：{detail.message}</span>
                    </li>
                  ))}
                </ul>
              </details>
            ) : null}
          </div>
        ) : null}
        {!customTemplates.length ? (
          <div className="template-import-empty">
            <div>
              <strong>还没有导入自己的模板</strong>
              <p>选择旧版导出的 .txt 或 .json 文件，绑定数据表和字段后即可保存并试打一条记录。</p>
            </div>
            <div className="template-import-empty-actions">
              <button
                className="small-button small-button-accent"
                disabled={isTemplateImporting}
                onClick={() => templateUploadRef.current?.click()}
                type="button"
              >
                选择多个模板文件
              </button>
              <button
                className="small-button"
                disabled={isTemplateImporting}
                onClick={() => onCopyTemplate(activeTemplate)}
                type="button"
              >
                复制测试模板开始
              </button>
            </div>
          </div>
        ) : null}
        <div className="template-list">
          {orderedTemplates.map((template) => (
            <div
              className={
                template.id === activeTemplateId ? 'template-row template-row-active' : 'template-row'
              }
              key={template.id}
            >
              <div className="template-row-main">
                <div className="template-row-title">
                  <strong>{template.name}</strong>
                  <StatusChip
                    label={isTemplateReadyToUse(template) ? '可打印' : '草稿'}
                    tone={isTemplateReadyToUse(template) ? 'cool' : 'warm'}
                  />
                </div>
                <p>
                  {DOCUMENT_KIND_LABELS[template.documentKind]} ·{' '}
                  {template.isBuiltIn ? '系统测试模板' : '自定义模板'}
                </p>
                <p>{template.mainTableName || '未设置主表'}</p>
              </div>
              <div className="template-row-actions">
                <button disabled={isTemplateImporting} onClick={() => onUseTemplate(template.id)} type="button">
                  {isTemplateReadyToUse(template) ? '使用' : '继续设置'}
                </button>
                <button disabled={isTemplateImporting} onClick={() => onEditTemplate(template)} type="button">
                  编辑
                </button>
                <button disabled={isTemplateImporting} onClick={() => onCopyTemplate(template)} type="button">
                  复制
                </button>
                {!template.isBuiltIn ? (
                  <button
                    aria-label={`删除自定义模板：${template.name}`}
                    className="danger-button"
                    disabled={isTemplateImporting}
                    onClick={(event) => onDeleteTemplate(template, event.currentTarget)}
                    type="button"
                  >
                    删除
                  </button>
                ) : (
                  <button className="protected-button" disabled title="系统测试模板不可删除" type="button">
                    测试模板
                  </button>
                )}
              </div>
            </div>
          ))}
        </div>
      </section>

      {editingTemplate ? (
        <TemplateEditor
          key={editingTemplate.id}
          dataSourceSchema={dataSourceSchema}
          onCancel={onCancelEdit}
          onSave={onSaveTemplate}
          template={editingTemplate}
        />
      ) : (
        <TemplateFieldOverview template={activeTemplate} />
      )}
    </>
  )
}

function TemplateDeleteDialog({
  onCancel,
  onConfirm,
  templates,
}: {
  onCancel: () => void
  onConfirm: () => void
  templates: PrintTemplate[]
}) {
  const isBulk = templates.length > 1
  const cancelButtonRef = useRef<HTMLButtonElement>(null)
  const dialogRef = useRef<HTMLElement>(null)

  useEffect(() => {
    cancelButtonRef.current?.focus()

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        onCancel()
        return
      }

      if (event.key !== 'Tab' || !dialogRef.current) {
        return
      }

      const focusableElements = Array.from(
        dialogRef.current.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'),
      )
      const firstElement = focusableElements[0]
      const lastElement = focusableElements[focusableElements.length - 1]
      if (!firstElement || !lastElement) {
        return
      }

      if (event.shiftKey && document.activeElement === firstElement) {
        event.preventDefault()
        lastElement.focus()
      } else if (!event.shiftKey && document.activeElement === lastElement) {
        event.preventDefault()
        firstElement.focus()
      }
    }

    document.addEventListener('keydown', handleKeyDown)
    return () => document.removeEventListener('keydown', handleKeyDown)
  }, [onCancel])

  return (
    <div
      className="template-delete-backdrop"
      onMouseDown={(event) => {
        if (event.currentTarget === event.target) {
          onCancel()
        }
      }}
    >
      <section
        aria-describedby="template-delete-description"
        aria-labelledby="template-delete-title"
        aria-modal="true"
        className="template-delete-dialog"
        ref={dialogRef}
        role="dialog"
      >
        <p className="eyebrow">模板管理</p>
        <h2 id="template-delete-title">{isBulk ? `删除选中的 ${templates.length} 个模板？` : '删除自定义模板？'}</h2>
        <p id="template-delete-description">
          {isBulk ? '将永久删除下面这些模板及其排版设置。此操作无法撤销。' : `将永久删除“${templates[0]?.name ?? ''}”及其排版设置。此操作无法撤销。`}
        </p>
        {isBulk ? (
          <ul className="template-delete-list">
            {templates.map((template) => (
              <li key={template.id}>{template.name}</li>
            ))}
          </ul>
        ) : null}
        <p className="template-delete-note">
          已经开始的打印使用点击时的单据快照，不受本次删除影响。
        </p>
        <div className="template-delete-actions">
          <button ref={cancelButtonRef} onClick={onCancel} type="button">
            取消
          </button>
          <button className="template-delete-confirm" onClick={onConfirm} type="button">
            {isBulk ? `删除 ${templates.length} 个模板` : '删除模板'}
          </button>
        </div>
      </section>
    </div>
  )
}

function TemplateDesigner({
  dataSourceSchema,
  isDataPrintAllowed,
  isTemplateActive,
  onCancel,
  onSave,
  pdfStatus,
  saveError,
  snapshot,
  template,
}: {
  dataSourceSchema: DataSourceSchema | null
  isDataPrintAllowed: boolean
  isTemplateActive: boolean
  onCancel: () => void
  onSave: (template: PrintTemplate) => void
  pdfStatus: PdfServiceStatus
  saveError: string | null
  snapshot: PiSnapshot | null
  template: PrintTemplate
}) {
  const [draft, setDraft] = useState(template)
  const [selected, setSelected] = useState<DesignerSelection | null>(null)
  const [busyAction, setBusyAction] = useState<'print' | null>(null)
  const designerHeadingRef = useRef<HTMLHeadingElement>(null)
  const previewFrameRef = useRef<HTMLIFrameElement>(null)
  const saveErrorRef = useRef<HTMLParagraphElement>(null)
  const staticImageInputRef = useRef<HTMLInputElement>(null)
  const staticImageUploadButtonRef = useRef<HTMLButtonElement>(null)
  const shouldFocusStaticImageUploadRef = useRef(false)
  const [staticImageFocusRequest, setStaticImageFocusRequest] = useState(0)
  const [designerNotice, setDesignerNotice] = useState<string | null>(null)
  const [staticImageNotice, setStaticImageNotice] = useState<string | null>(null)
  const [isStaticImageProcessing, setIsStaticImageProcessing] = useState(false)
  const [isDesignerLeftCollapsed, setIsDesignerLeftCollapsed] = useState(false)
  const [isDesignerRightCollapsed, setIsDesignerRightCollapsed] = useState(
    () => typeof window !== 'undefined' && window.innerWidth < 1180,
  )
  const tables = useMemo(() => collectOfficialTables(draft), [draft])
  const images = useMemo(() => collectOfficialImages(draft), [draft])
  const selectedTableId = selected?.tableId || getTableIdFromDesignId(selected?.designId ?? '')
  const selectedTable = tables.find((table) => table.id === selectedTableId)
  const selectedImage = images.find((image) => image.id === selected?.designId)
  const selectedImageDefaultWidthMm = selected?.designId.startsWith('attachment:') ? 32 : 48
  const selectedStyle = selected?.designId
    ? draft.designOverrides?.nodeStyles?.[selected.designId] ?? {}
    : {}
  const selectedTableStyle = selectedTable
    ? draft.designOverrides?.nodeStyles?.[selectedTable.id] ?? {}
    : {}
  const selectedText = selected?.designId ? getDesignTargetText(draft, selected.designId) : ''
  const previewPayload = useMemo(
    () => buildDesignerPayload(draft, snapshot, selected?.designId),
    [draft, selected?.designId, snapshot],
  )
  const previewHtml = useMemo(
    () => (previewPayload ? buildPrintDocument(previewPayload) : ''),
    [previewPayload],
  )
  const mainTableOption = dataSourceSchema?.tables.find((table) => table.name === draft.mainTableName)
  const itemTableOption = dataSourceSchema?.tables.find((table) => table.name === draft.itemTableName)
  const mainFieldOptions = mainTableOption?.fields ?? []
  const itemFieldOptions = itemTableOption?.fields ?? []
  const unboundFields = [...draft.mainFields, ...draft.itemFields].filter((field) => !field.label.trim())
  const missingDataSourceBindings = getMissingTemplateDataSourceBindings(
    draft,
    dataSourceSchema,
  )
  const missingStaticImageCount = getMissingStaticTemplateImageCount(draft)
  const hasUnsavedTemplateChanges = draft !== template
  const hasMatchingOfficialSnapshot = Boolean(
    snapshot?.selectedRecordIds.length &&
      snapshot.context.mainTableName === draft.mainTableName.trim() &&
      snapshot.context.itemTableName === draft.itemTableName.trim() &&
      snapshot.payload.documents.length &&
      snapshot.payload.documents.every((document) => Boolean(document.official)),
  )
  const canRenderPdf =
    isDataPrintAllowed &&
    isTemplateActive &&
    !hasUnsavedTemplateChanges &&
    missingDataSourceBindings.length === 0 &&
    missingStaticImageCount === 0 &&
    hasMatchingOfficialSnapshot &&
    Boolean(previewPayload) &&
    pdfStatus === 'online' &&
    !busyAction &&
    !isStaticImageProcessing
  const isDesignerFocusMode = isDesignerLeftCollapsed && isDesignerRightCollapsed

  useEffect(() => {
    designerHeadingRef.current?.focus()
  }, [])

  useEffect(() => {
    setDraft(template)
    setSelected(null)
    setDesignerNotice(null)
    setStaticImageNotice(null)
  }, [template])

  useEffect(() => {
    if (!saveError) {
      return
    }
    saveErrorRef.current?.focus()
  }, [saveError])

  useEffect(() => {
    if (
      !shouldFocusStaticImageUploadRef.current ||
      !selectedImage ||
      isDesignerRightCollapsed
    ) {
      return
    }

    shouldFocusStaticImageUploadRef.current = false
    const frame = window.requestAnimationFrame(() => {
      staticImageUploadButtonRef.current?.focus()
    })
    return () => window.cancelAnimationFrame(frame)
  }, [isDesignerRightCollapsed, selectedImage, staticImageFocusRequest])

  useEffect(() => {
    const handleMessage = (event: MessageEvent) => {
      if (event.source !== previewFrameRef.current?.contentWindow) {
        return
      }

      if (isStaticImageProcessing) {
        return
      }

      const data = event.data as DesignerMessage
      if (data?.type === 'bitable-print-table-resize' && data.tableId && data.widths?.length) {
        updateTableColumnWidths(data.tableId, data.widths)
        setSelected({
          designId: data.tableId,
          kind: 'table',
          tableId: data.tableId,
        })
        setDesignerNotice('表格列宽已调整。')
        return
      }

      if (
        data?.type === 'bitable-print-image-move' &&
        data.designId &&
        typeof data.xMm === 'number' &&
        typeof data.yMm === 'number'
      ) {
        updateImagePosition(data.designId, data.xMm, data.yMm)
        setSelected({
          designId: data.designId,
          kind: 'image',
          tableId: '',
        })
        setDesignerNotice('图片位置已调整。')
        return
      }

      if (!data?.type || !data.designId) {
        return
      }

      if (data.type === 'bitable-print-design-drop' && data.field) {
        applyFieldToTarget(
          {
            designId: data.designId,
            kind: data.kind || 'element',
            tableId: data.tableId || getTableIdFromDesignId(data.designId),
          },
          data.field,
        )
        return
      }

      if (data.type !== 'bitable-print-design-select') {
        return
      }

      setSelected({
        designId: data.designId,
        kind: data.kind || 'element',
        tableId: data.tableId || getTableIdFromDesignId(data.designId),
      })
    }

    window.addEventListener('message', handleMessage)
    return () => window.removeEventListener('message', handleMessage)
  })

  function applyFieldToTarget(target: DesignerSelection, field: DesignerFieldSource) {
    setSelected(target)
    setDraft((current) => bindFieldToDesignTarget(current, target.designId, field))
    setDesignerNotice(`${field.source === 'main' ? '主表' : '明细'}字段「${field.fieldName}」已放入模板。`)
  }

  function handleFieldDragStart(event: DragEvent<HTMLElement>, field: DesignerFieldSource) {
    const payload = JSON.stringify(field)
    event.dataTransfer.setData('application/x-bitable-print-field', payload)
    event.dataTransfer.setData('text/plain', payload)
    event.dataTransfer.effectAllowed = 'copy'
  }

  function handleFieldClick(field: DesignerFieldSource) {
    if (!selected) {
      setDesignerNotice('先点击中间模板里的文字块或表格单元格，再点字段即可放入。')
      return
    }

    applyFieldToTarget(selected, field)
  }

  function updateSelectedText(value: string) {
    if (!selected?.designId) {
      return
    }

    setDraft((current) => updateDesignTargetText(current, selected.designId, value))
    setDesignerNotice('选中位置的文字已更新。')
  }

  function updateDraft<K extends keyof PrintTemplate>(key: K, value: PrintTemplate[K]) {
    setDraft((current) => ({
      ...current,
      [key]: value,
    }))
  }

  function updateMainFieldMapping(key: string, label: string) {
    setDraft((current) => ({
      ...current,
      mainFields: current.mainFields.map((field) =>
        field.key === key ? { ...field, label } : field,
      ),
    }))
  }

  function updateItemFieldMapping(key: string, label: string) {
    setDraft((current) => ({
      ...current,
      itemFields: current.itemFields.map((field) =>
        field.key === key ? { ...field, label } : field,
      ),
    }))
  }

  function selectMainTable(tableName: string) {
    const table = dataSourceSchema?.tables.find((current) => current.name === tableName)
    updateDraft('mainTableName', tableName)
    if (table && !table.fields.some((field) => field.name === draft.linkedItemsFieldName)) {
      updateDraft('linkedItemsFieldName', '')
    }
  }

  function updateDesignOverrides(nextOverrides: TemplateDesignOverrides) {
    setDraft((current) => ({
      ...current,
      designOverrides: nextOverrides,
    }))
  }

  function updatePageSetting<K extends keyof NonNullable<TemplateDesignOverrides['pageSettings']>>(
    key: K,
    value: NonNullable<TemplateDesignOverrides['pageSettings']>[K],
  ) {
    const current = draft.designOverrides ?? {}
    updateDesignOverrides({
      ...current,
      pageSettings: {
        ...current.pageSettings,
        [key]: value,
      },
    })
  }

  function updateSelectedStyle(patch: TemplateNodeStyleOverride) {
    if (!selected?.designId) {
      return
    }

    const current = draft.designOverrides ?? {}
    updateDesignOverrides({
      ...current,
      nodeStyles: {
        ...current.nodeStyles,
        [selected.designId]: {
          ...current.nodeStyles?.[selected.designId],
          ...patch,
        },
      },
    })
  }

  function updateTableStyle(tableId: string, patch: TemplateNodeStyleOverride) {
    const current = draft.designOverrides ?? {}
    updateDesignOverrides({
      ...current,
      nodeStyles: {
        ...current.nodeStyles,
        [tableId]: {
          ...current.nodeStyles?.[tableId],
          ...patch,
        },
      },
    })
  }

  function updateTableColumnWidths(tableId: string, widths: number[]) {
    const table = tables.find((current) => current.id === tableId)
    if (!table) {
      return
    }

    const nextWidths = normalizeColumnWidths(
      table.columnWidths.map((fallback, index) => sanitizeColumnWidth(widths[index], fallback)),
    )
    const current = draft.designOverrides ?? {}
    updateDesignOverrides({
      ...current,
      tableColumnWidths: {
        ...current.tableColumnWidths,
        [tableId]: nextWidths,
      },
    })
  }

  function updateTableColumnWidth(tableId: string, columnIndex: number, width: number) {
    const table = tables.find((current) => current.id === tableId)
    if (!table) {
      return
    }

    const current = draft.designOverrides ?? {}
    const existing = current.tableColumnWidths?.[tableId] ?? table.columnWidths
    const nextWidths = existing.map((currentWidth, index) => (index === columnIndex ? width : currentWidth))
    updateDesignOverrides({
      ...current,
      tableColumnWidths: {
        ...current.tableColumnWidths,
        [tableId]: nextWidths,
      },
    })
  }

  function updateImagePosition(designId: string, xMm: number, yMm: number) {
    const current = draft.designOverrides ?? {}
    updateDesignOverrides({
      ...current,
      nodeStyles: {
        ...current.nodeStyles,
        [designId]: {
          ...current.nodeStyles?.[designId],
          imageOffsetXMm: xMm,
          imageOffsetYMm: yMm,
        },
      },
    })
  }

  async function handleStaticImageFile(file: File) {
    const designId = selectedImage?.id
    if (!designId || isStaticImageProcessing) {
      return
    }

    const existingAssets = draft.designOverrides?.staticImages ?? {}

    setIsStaticImageProcessing(true)
    setStaticImageNotice('正在处理本地图片…')

    try {
      const asset = await prepareStaticTemplateImage(file)
      const existingBytes = Object.entries(existingAssets).reduce(
        (total, [assetId, current]) => total + (assetId === designId ? 0 : current.byteSize),
        0,
      )
      if (existingBytes + asset.byteSize > MAX_STATIC_TEMPLATE_IMAGES_PER_TEMPLATE_BYTES) {
        throw new Error('这个模板的固定图片合计不能超过 1 MB，请选择更小的图片。')
      }

      setDraft((current) => updateStaticTemplateImage(current, designId, asset))
      setStaticImageNotice(`已加入图片“${asset.fileName}”，保存模板后会保留在当前浏览器。`)
    } catch (error) {
      setStaticImageNotice(error instanceof Error ? error.message : '图片处理失败，请重新选择。')
    } finally {
      setIsStaticImageProcessing(false)
      window.setTimeout(() => staticImageUploadButtonRef.current?.focus(), 0)
    }
  }

  async function printDesignerDocument() {
    if (!previewPayload || !canRenderPdf) {
      return
    }

    setBusyAction('print')
    try {
      void notifyHost('正在打开系统打印对话框。')
      await printDirectly({
        ...previewPayload,
        designMode: false,
        selectedDesignId: undefined,
      })
    } catch (error) {
      const message = error instanceof Error ? error.message : '打印失败。'
      setDesignerNotice(message)
      await notifyHost(message)
    } finally {
      setBusyAction(null)
    }
  }

  function toggleDesignerFocusMode() {
    if (isDesignerFocusMode) {
      setIsDesignerLeftCollapsed(false)
      setIsDesignerRightCollapsed(false)
      return
    }

    setIsDesignerLeftCollapsed(true)
    setIsDesignerRightCollapsed(true)
  }

  const pageSettings = draft.designOverrides?.pageSettings ?? {}
  const designerShellClassName = [
    'designer-shell',
    isDesignerLeftCollapsed ? 'designer-shell-left-collapsed' : '',
    isDesignerRightCollapsed ? 'designer-shell-right-collapsed' : '',
    isDesignerFocusMode ? 'designer-shell-focus-mode' : '',
  ]
    .filter(Boolean)
    .join(' ')

  return (
    <div aria-busy={isStaticImageProcessing} className={designerShellClassName}>
      <header className="designer-topbar">
        <div>
          <p className="eyebrow">Template Designer</p>
          <h1 ref={designerHeadingRef} tabIndex={-1}>
            {draft.name}
          </h1>
          {saveError ? (
            <p
              aria-live="assertive"
              className="designer-save-error"
              ref={saveErrorRef}
              role="alert"
              tabIndex={-1}
            >
              {saveError}
            </p>
          ) : null}
        </div>
        <div className="designer-topbar-actions">
          <button
            className="small-button"
            disabled={isStaticImageProcessing}
            onClick={() => setIsDesignerLeftCollapsed((current) => !current)}
            type="button"
          >
            {isDesignerLeftCollapsed ? '显示字段栏' : '收起字段栏'}
          </button>
          <button
            className="small-button"
            disabled={isStaticImageProcessing}
            onClick={() => setIsDesignerRightCollapsed((current) => !current)}
            type="button"
          >
            {isDesignerRightCollapsed ? '显示设置栏' : '收起设置栏'}
          </button>
          <button
            className="small-button"
            aria-pressed={isDesignerFocusMode}
            disabled={isStaticImageProcessing}
            onClick={toggleDesignerFocusMode}
            type="button"
          >
            {isDesignerFocusMode ? '退出专注' : '专注预览'}
          </button>
          <button
            className="small-button"
            disabled={isStaticImageProcessing}
            onClick={onCancel}
            type="button"
          >
            退出编辑
          </button>
          <button
            className="small-button small-button-accent"
            disabled={!canRenderPdf}
            onClick={() => void printDesignerDocument()}
            title={
              missingDataSourceBindings.length
                ? '请先设置主表、明细表和关联字段'
                : missingStaticImageCount
                  ? `请先手动上传 ${missingStaticImageCount} 张固定图片`
                : !isTemplateActive || hasUnsavedTemplateChanges
                  ? '请先保存并使用模板，再读取当前记录'
                : hasMatchingOfficialSnapshot
                  ? '打开系统打印对话框'
                  : '请先保存模板并在飞书表格中选择记录'
            }
            type="button"
          >
            {busyAction === 'print' ? '准备打印…' : '打印'}
          </button>
          <button
            className="small-button"
            disabled={isStaticImageProcessing}
            onClick={() => onSave(draft)}
            type="button"
          >
            {missingDataSourceBindings.length || missingStaticImageCount ? '保存草稿' : '保存并使用'}
          </button>
        </div>
      </header>

      <aside className="designer-left designer-panel">
        <div className="designer-scroll">
          <section className="designer-section">
            <h2>基础信息</h2>
            <label className="setting-field">
              <span>模板名称</span>
              <input value={draft.name} onChange={(event) => updateDraft('name', event.target.value)} />
            </label>
            <label className="setting-field">
              <span>单据类型</span>
              <select
                value={draft.documentKind}
                onChange={(event) => updateDraft('documentKind', event.target.value as DocumentKind)}
              >
                {Object.entries(DOCUMENT_KIND_LABELS).map(([kind, label]) => (
                  <option key={kind} value={kind}>
                    {label}
                  </option>
                ))}
              </select>
            </label>
          </section>

          {images.length ? (
            <section className="designer-section">
              <div className="panel-heading-row">
                <h2>固定图片</h2>
                <StatusChip
                  label={missingStaticImageCount ? `${missingStaticImageCount} 张待上传` : '已就绪'}
                  tone={missingStaticImageCount ? 'warm' : 'cool'}
                />
              </div>
              <p className={missingStaticImageCount ? 'designer-binding-alert' : 'designer-binding-ready'} role="status">
                {missingStaticImageCount
                  ? '旧模板中的 Logo、印章等外链图片不会自动导入。请选择图片位置，再从本机手动上传。'
                  : '固定图片已保存在当前浏览器，可用于打印、PDF 和长图。'}
              </p>
              <div className="designer-image-list" aria-label="模板固定图片">
                {images.map((image) => (
                  <button
                    className={selected?.designId === image.id ? 'designer-image-list-button is-active' : 'designer-image-list-button'}
                    disabled={isStaticImageProcessing}
                    key={image.id}
                    onClick={() => {
                      shouldFocusStaticImageUploadRef.current = true
                      setStaticImageFocusRequest((current) => current + 1)
                      setSelected({ designId: image.id, kind: 'image', tableId: '' })
                      setIsDesignerRightCollapsed(false)
                    }}
                    type="button"
                  >
                    <span>{image.label}</span>
                    <small>{image.hasSource ? image.fileName || '已上传' : '待上传'}</small>
                  </button>
                ))}
              </div>
            </section>
          ) : null}

          <section className="designer-section">
            <h2>源数据</h2>
            <label className="setting-field">
              <span>主表</span>
              <DataSourceSelect
                id="designer-main-table"
                options={dataSourceSchema?.tables.map((table) => table.name) ?? []}
                placeholder="选择主表"
                value={draft.mainTableName}
                onChange={selectMainTable}
              />
            </label>
            <label className="setting-field">
              <span>明细表</span>
              <DataSourceSelect
                id="designer-item-table"
                options={dataSourceSchema?.tables.map((table) => table.name) ?? []}
                placeholder="选择明细表"
                value={draft.itemTableName}
                onChange={(value) => updateDraft('itemTableName', value)}
              />
            </label>
            <label className="setting-field">
              <span>关联字段</span>
              <DataSourceSelect
                id="designer-link-field"
                options={mainFieldOptions.map((field) => field.name)}
                placeholder="选择关联字段"
                value={draft.linkedItemsFieldName}
                onChange={(value) => updateDraft('linkedItemsFieldName', value)}
              />
            </label>
            {missingDataSourceBindings.length ? (
              <p className="designer-binding-alert" role="status">
                {missingDataSourceBindings.includes(DATA_SOURCE_CONFIRMATION_LABEL)
                  ? '排版样式已经导入，但飞书字段结构尚未读取完成。可以先保存草稿，读取完成后再确认数据源。'
                  : `排版样式已经导入，还差：${missingDataSourceBindings.join('、')}。可以先保存草稿，补齐后再保存即可读取记录。`}
              </p>
            ) : (
              <p className="designer-binding-ready" role="status">
                数据源已设置，保存后会立即读取当前勾选记录。
              </p>
            )}
          </section>

          <section className="designer-section">
            <div className="panel-heading-row">
              <h2>可拖拽字段</h2>
              <StatusChip label={dataSourceSchema?.source === 'mock' ? '样例数据' : '飞书数据'} />
            </div>
            <p className="hint-text">
              把字段拖到中间模板的文字块或表格单元格上；也可以先点中间位置，再点这里的字段。
            </p>
            <FieldSourceList
              fields={mainFieldOptions}
              title={draft.mainTableName || '主表字段'}
              source="main"
              onFieldClick={handleFieldClick}
              onFieldDragStart={handleFieldDragStart}
            />
            <FieldSourceList
              fields={itemFieldOptions}
              title={draft.itemTableName || '明细字段'}
              source="item"
              onFieldClick={handleFieldClick}
              onFieldDragStart={handleFieldDragStart}
            />
            {designerNotice ? (
              <p aria-live="polite" className="designer-notice" role="status">
                {designerNotice}
              </p>
            ) : null}
          </section>

          <section className="designer-section">
            <div className="panel-heading-row">
              <h2>字段映射</h2>
              <StatusChip
                label={unboundFields.length ? `${unboundFields.length} 个未绑定` : '已绑定'}
                tone={unboundFields.length ? 'warm' : 'cool'}
              />
            </div>
            <div className="designer-mapping-group">
              <h3>主表字段</h3>
              {draft.mainFields.map((field) => (
                <label className="designer-mapping-row" key={field.key}>
                  <span title={field.key}>{field.key}</span>
                  <DataSourceSelect
                    id={`designer-main-${field.key}`}
                    options={mainFieldOptions.map((option) => option.name)}
                    placeholder="绑定主表字段"
                    value={field.label}
                    onChange={(value) => updateMainFieldMapping(field.key, value)}
                  />
                </label>
              ))}
            </div>
            <div className="designer-mapping-group">
              <h3>明细字段</h3>
              {draft.itemFields.map((field) => (
                <label className="designer-mapping-row" key={field.key}>
                  <span title={field.key}>{field.key}</span>
                  <DataSourceSelect
                    id={`designer-item-${field.key}`}
                    options={itemFieldOptions.map((option) => option.name)}
                    placeholder="绑定明细字段"
                    value={field.label}
                    onChange={(value) => updateItemFieldMapping(field.key, value)}
                  />
                </label>
              ))}
            </div>
          </section>
        </div>
      </aside>

      <main className="designer-canvas">
        {(isDesignerLeftCollapsed || isDesignerRightCollapsed) ? (
          <div className="designer-canvas-controls" aria-label="设计台侧栏控制">
            {isDesignerLeftCollapsed ? (
              <button
                className="small-button"
                onClick={() => setIsDesignerLeftCollapsed(false)}
                type="button"
              >
                显示字段栏
              </button>
            ) : null}
            {isDesignerRightCollapsed ? (
              <button
                className="small-button"
                onClick={() => setIsDesignerRightCollapsed(false)}
                type="button"
              >
                显示设置栏
              </button>
            ) : null}
          </div>
        ) : null}
        <iframe
          className="designer-preview-frame"
          ref={previewFrameRef}
          sandbox="allow-scripts"
          title="模板实时预览"
          srcDoc={previewHtml}
        />
      </main>

      <aside className="designer-right designer-panel">
        <div className="designer-scroll">
          <section className="designer-section">
            <h2>页面</h2>
            <label className="setting-field">
              <span>输出模式</span>
              <select
                value={pageSettings.pageMode ?? draft.printSettings.layout.pageMode}
                onChange={(event) => updatePageSetting('pageMode', event.target.value as PageMode)}
              >
                {Object.entries(PAGE_MODE_LABELS).map(([mode, label]) => (
                  <option key={mode} value={mode}>
                    {label}
                  </option>
                ))}
              </select>
            </label>
            <NumberSettingInput
              label="基础字号 pt"
              min={6}
              max={18}
              step={0.5}
              value={pageSettings.fontSizePt ?? draft.printSettings.layout.fontSizePt}
              onChange={(value) => updatePageSetting('fontSizePt', value)}
            />
            <NumberSettingInput
              label="基础行距"
              min={0.9}
              max={2.4}
              step={0.05}
              value={pageSettings.lineHeight ?? 1.5}
              onChange={(value) => updatePageSetting('lineHeight', value)}
            />
            <NumberSettingInput
              label="左右边距 mm"
              min={3}
              max={30}
              step={0.5}
              value={pageSettings.pagePaddingXMm ?? draft.printSettings.layout.pagePaddingXMm}
              onChange={(value) => updatePageSetting('pagePaddingXMm', value)}
            />
          </section>

          <section className="designer-section">
            <h2>选中元素</h2>
            {selected ? (
              <>
                <p className="designer-selected-id">{selected.kind} · {selected.designId}</p>
                {selected.kind === 'cell' || selected.kind === 'text' ? (
                  <label className="setting-field">
                    <span>文字/字段变量</span>
                    <textarea
                      rows={3}
                      value={selectedText}
                      onChange={(event) => updateSelectedText(event.target.value)}
                    />
                    <small>字段写成 [字段名]，或从左侧拖字段放进来。</small>
                  </label>
                ) : null}
                <label className="setting-field">
                  <span>字体</span>
                  <select
                    value={selectedStyle.fontFamily ?? ''}
                    onChange={(event) =>
                      updateSelectedStyle({ fontFamily: event.target.value || undefined })
                    }
                  >
                    {FONT_OPTIONS.map((font) => (
                      <option key={font.label} value={font.value}>
                        {font.label}
                      </option>
                    ))}
                  </select>
                </label>
                <NumberSettingInput
                  label="选中字号 pt"
                  min={6}
                  max={28}
                  step={0.5}
                  value={selectedStyle.fontSizePt ?? pageSettings.fontSizePt ?? draft.printSettings.layout.fontSizePt}
                  onChange={(value) => updateSelectedStyle({ fontSizePt: value })}
                />
                <NumberSettingInput
                  label="选中行距"
                  min={0.8}
                  max={2.6}
                  step={0.05}
                  value={selectedStyle.lineHeight ?? pageSettings.lineHeight ?? 1.5}
                  onChange={(value) => updateSelectedStyle({ lineHeight: value })}
                />
                <label className="setting-field setting-checkbox">
                  <input
                    checked={Boolean(selectedStyle.bold)}
                    type="checkbox"
                    onChange={(event) => updateSelectedStyle({ bold: event.target.checked })}
                  />
                  <span>加粗</span>
                </label>
                <label className="setting-field">
                  <span>对齐</span>
                  <select
                    value={selectedStyle.textAlign ?? 'left'}
                    onChange={(event) => updateSelectedStyle({ textAlign: event.target.value as TextAlign })}
                  >
                    <option value="left">左对齐</option>
                    <option value="center">居中</option>
                    <option value="right">右对齐</option>
                  </select>
                </label>
                <NumberSettingInput
                  label="内边距 mm"
                  min={0}
                  max={8}
                  step={0.2}
                  value={selectedStyle.paddingMm ?? 0}
                  onChange={(value) => updateSelectedStyle({ paddingMm: value })}
                />
                {selected.kind === 'image' ? (
                  <>
                    {selectedImage ? (
                      <div className="designer-static-image-upload">
                        <p>
                          {selectedImage.hasSource
                            ? `当前图片：${selectedImage.fileName || '已上传图片'}`
                            : '这张固定图片尚未上传。'}
                        </p>
                        <input
                          accept="image/jpeg,image/png,image/webp,.jpg,.jpeg,.png,.webp"
                          aria-hidden="true"
                          hidden
                          ref={staticImageInputRef}
                          tabIndex={-1}
                          type="file"
                          onChange={(event) => {
                            const file = event.currentTarget.files?.[0]
                            event.currentTarget.value = ''
                            if (file) {
                              void handleStaticImageFile(file)
                            }
                          }}
                        />
                        <button
                          aria-describedby="designer-static-image-help"
                          className="small-button"
                          disabled={isStaticImageProcessing}
                          onClick={() => staticImageInputRef.current?.click()}
                          ref={staticImageUploadButtonRef}
                          type="button"
                        >
                          {isStaticImageProcessing
                            ? '正在处理…'
                            : selectedImage.hasSource
                              ? '重新选择图片'
                              : '从本机选择图片'}
                        </button>
                        <small id="designer-static-image-help">
                          支持 PNG、JPEG、WebP；图片会压缩后保存在当前浏览器，不会上传服务器。
                        </small>
                        {staticImageNotice ? (
                          <p aria-live="polite" className="designer-static-image-notice" role="status">
                            {staticImageNotice}
                          </p>
                        ) : null}
                      </div>
                    ) : null}
                    <NumberSettingInput
                      label="横向位置 mm"
                      min={-80}
                      max={220}
                      step={1}
                      value={selectedStyle.imageOffsetXMm ?? selectedImage?.offsetXMm ?? 0}
                      onChange={(value) => updateSelectedStyle({ imageOffsetXMm: value })}
                    />
                    <NumberSettingInput
                      label="纵向位置 mm"
                      min={-80}
                      max={260}
                      step={1}
                      value={selectedStyle.imageOffsetYMm ?? selectedImage?.offsetYMm ?? 0}
                      onChange={(value) => updateSelectedStyle({ imageOffsetYMm: value })}
                    />
                    <NumberSettingInput
                      label="图片宽度 mm"
                      min={8}
                      max={120}
                      step={1}
                      value={selectedStyle.imageWidthMm ?? selectedImage?.widthMm ?? selectedImageDefaultWidthMm}
                      onChange={(value) => updateSelectedStyle({ imageWidthMm: value })}
                    />
                  </>
                ) : null}
              </>
            ) : (
              <p className="muted-text">点击中间预览里的文字、表格单元格或图片后，在这里调整样式。</p>
            )}
          </section>

          {selectedTable ? (
            <section className="designer-section">
              <h2>表格列宽</h2>
              <p className="muted-text">{selectedTable.label}。可以拖动预览表格里的竖线，也可以在这里输入数值。</p>
              <NumberSettingInput
                label="整表行距"
                min={0.9}
                max={2.6}
                step={0.05}
                value={selectedTableStyle.lineHeight ?? pageSettings.lineHeight ?? 1.5}
                onChange={(value) => updateTableStyle(selectedTable.id, { lineHeight: value })}
              />
              <NumberSettingInput
                label="整表单元格留白 mm"
                min={0}
                max={8}
                step={0.2}
                value={selectedTableStyle.paddingMm ?? 1.8}
                onChange={(value) => updateTableStyle(selectedTable.id, { paddingMm: value })}
              />
              {(draft.designOverrides?.tableColumnWidths?.[selectedTable.id] ?? selectedTable.columnWidths).map(
                (width, index) => (
                  <NumberSettingInput
                    key={`${selectedTable.id}-${index}`}
                    label={`第 ${index + 1} 列 %`}
                    min={3}
                    max={70}
                    step={0.1}
                    value={width}
                    onChange={(value) => updateTableColumnWidth(selectedTable.id, index, value)}
                  />
                ),
              )}
            </section>
          ) : null}
        </div>
      </aside>
    </div>
  )
}

function sanitizeColumnWidth(value: number | undefined, fallback: number): number {
  return Number.isFinite(value) ? Math.max(3, value as number) : Math.max(3, fallback)
}

function normalizeColumnWidths(widths: number[]): number[] {
  const total = widths.reduce((sum, width) => sum + width, 0)
  if (!Number.isFinite(total) || total <= 0) {
    return widths
  }

  return widths.map((width) => Number.parseFloat(((width / total) * 100).toFixed(3)))
}

function FieldSourceList({
  fields,
  onFieldClick,
  onFieldDragStart,
  source,
  title,
}: {
  fields: DataSourceSchema['tables'][number]['fields']
  onFieldClick: (field: DesignerFieldSource) => void
  onFieldDragStart: (event: DragEvent<HTMLElement>, field: DesignerFieldSource) => void
  source: DesignerFieldSource['source']
  title: string
}) {
  return (
    <div className="field-source-group">
      <h3>{title}</h3>
      {fields.length ? (
        <div className="field-source-list">
          {fields.map((field) => {
            const fieldSource: DesignerFieldSource = {
              source,
              fieldName: field.name,
              fieldType: field.type,
            }

            return (
              <button
                className="field-source-card"
                draggable
                key={field.id}
                onClick={() => onFieldClick(fieldSource)}
                onDragStart={(event) => onFieldDragStart(event, fieldSource)}
                title={`${field.name} · ${field.type}`}
                type="button"
              >
                <span>{field.name}</span>
                <small>{source === 'main' ? '主表' : '明细'}</small>
              </button>
            )
          })}
        </div>
      ) : (
        <p className="muted-text">选择数据表后显示字段。</p>
      )}
    </div>
  )
}

function TemplateEditor({
  dataSourceSchema,
  onCancel,
  onSave,
  template,
}: {
  dataSourceSchema: DataSourceSchema | null
  onCancel: () => void
  onSave: (template: PrintTemplate) => void
  template: PrintTemplate
}) {
  const [draft, setDraft] = useState(template)

  useEffect(() => {
    setDraft(template)
  }, [template])

  function updateDraft<K extends keyof PrintTemplate>(key: K, value: PrintTemplate[K]) {
    setDraft((current) => ({
      ...current,
      [key]: value,
    }))
  }

  function updateText<K extends keyof TemplateTextSettings>(key: K, value: TemplateTextSettings[K]) {
    setDraft((current) => ({
      ...current,
      printSettings: {
        ...current.printSettings,
        text: {
          ...current.printSettings.text,
          [key]: value,
        },
      },
    }))
  }

  function updateItemHeader(key: ItemColumnKey, value: string) {
    setDraft((current) => ({
      ...current,
      printSettings: {
        ...current.printSettings,
        text: {
          ...current.printSettings.text,
          itemHeaders: {
            ...current.printSettings.text.itemHeaders,
            [key]: value,
          },
        },
      },
    }))
  }

  function updateLayout<K extends keyof TemplateLayoutSettings>(
    key: K,
    value: TemplateLayoutSettings[K],
  ) {
    setDraft((current) => ({
      ...current,
      printSettings: {
        ...current.printSettings,
        layout: {
          ...current.printSettings.layout,
          [key]: value,
        },
      },
    }))
  }

  function updateColumnWidth(key: ItemColumnKey, value: number) {
    setDraft((current) => ({
      ...current,
      printSettings: {
        ...current.printSettings,
        layout: {
          ...current.printSettings.layout,
          columnWidths: {
            ...current.printSettings.layout.columnWidths,
            [key]: value,
          },
        },
      },
    }))
  }

  const text = draft.printSettings.text
  const layout = draft.printSettings.layout
  const columnTotal = Object.values(layout.columnWidths).reduce((total, width) => total + width, 0)
  const mainTableOption = dataSourceSchema?.tables.find(
    (table) => table.name === draft.mainTableName,
  )
  const itemTableOption = dataSourceSchema?.tables.find(
    (table) => table.name === draft.itemTableName,
  )
  const mainFieldOptions = mainTableOption?.fields ?? []
  const itemFieldOptions = itemTableOption?.fields ?? []

  function updateMainFieldMapping(key: string, label: string) {
    setDraft((current) => ({
      ...current,
      mainFields: current.mainFields.map((field) =>
        field.key === key ? { ...field, label } : field,
      ),
    }))
  }

  function updateItemFieldMapping(key: string, label: string) {
    setDraft((current) => ({
      ...current,
      itemFields: current.itemFields.map((field) =>
        field.key === key ? { ...field, label } : field,
      ),
    }))
  }

  function selectMainTable(tableName: string) {
    const table = dataSourceSchema?.tables.find((current) => current.name === tableName)
    updateDraft('mainTableName', tableName)
    if (table && !table.fields.some((field) => field.name === draft.linkedItemsFieldName)) {
      updateDraft('linkedItemsFieldName', '')
    }
  }

  return (
    <section className="panel template-editor">
      <PanelTitle title="保存模板" />
      <div className="editor-section">
        <h3>基础信息</h3>
      <div className="form-grid">
        <label className="field-label" htmlFor="template-name">
          模板名称
        </label>
        <input
          id="template-name"
          value={draft.name}
          onChange={(event) => updateDraft('name', event.target.value)}
        />

        <label className="field-label" htmlFor="template-kind">
          单据类型
        </label>
        <select
          id="template-kind"
          value={draft.documentKind}
          onChange={(event) => updateDraft('documentKind', event.target.value as DocumentKind)}
        >
          {Object.entries(DOCUMENT_KIND_LABELS).map(([kind, label]) => (
            <option key={kind} value={kind}>
              {label}
            </option>
          ))}
        </select>

        <label className="field-label" htmlFor="template-main-table">
          主表
        </label>
        <DataSourceSelect
          id="template-main-table"
          options={dataSourceSchema?.tables.map((table) => table.name) ?? []}
          value={draft.mainTableName}
          onChange={selectMainTable}
          placeholder="输入或选择主表"
        />

        <label className="field-label" htmlFor="template-item-table">
          明细表
        </label>
        <DataSourceSelect
          id="template-item-table"
          options={dataSourceSchema?.tables.map((table) => table.name) ?? []}
          value={draft.itemTableName}
          onChange={(value) => updateDraft('itemTableName', value)}
          placeholder="输入或选择明细表"
        />

        <label className="field-label" htmlFor="template-link-field">
          关联字段
        </label>
        <DataSourceSelect
          id="template-link-field"
          options={mainFieldOptions.map((field) => field.name)}
          value={draft.linkedItemsFieldName}
          onChange={(value) => updateDraft('linkedItemsFieldName', value)}
          placeholder="输入或选择关联字段"
        />

        <label className="field-label" htmlFor="template-description">
          备注
        </label>
        <textarea
          id="template-description"
          rows={3}
          value={draft.description}
          onChange={(event) => updateDraft('description', event.target.value)}
        />
      </div>
      </div>

      {draft.officialTemplate ? <OfficialTemplateSummaryPanel template={draft} /> : null}

      <div className="editor-section">
        <h3>源数据字段映射</h3>
        <p className="hint-text">把模板需要的字段，绑定到你选择的主表和明细表字段。</p>
        <div className="mapping-list">
          <h4>主表字段</h4>
          {draft.mainFields.map((field) => (
            <label className="mapping-row" key={field.key}>
              <span>{field.key}</span>
              <DataSourceSelect
                id={`main-field-${field.key}`}
                options={mainFieldOptions.map((option) => option.name)}
                value={field.label}
                onChange={(value) => updateMainFieldMapping(field.key, value)}
                placeholder="选择主表字段"
              />
            </label>
          ))}
          <h4>明细字段</h4>
          {draft.itemFields.map((field) => (
            <label className="mapping-row" key={field.key}>
              <span>{field.key}</span>
              <DataSourceSelect
                id={`item-field-${field.key}`}
                options={itemFieldOptions.map((option) => option.name)}
                value={field.label}
                onChange={(value) => updateItemFieldMapping(field.key, value)}
                placeholder="选择明细字段"
              />
            </label>
          ))}
        </div>
      </div>

      <div className="editor-section">
        <h3>模板文字</h3>
        <div className="form-grid">
          <TextSettingInput
            label="公司名称"
            value={text.companyName}
            onChange={(value) => updateText('companyName', value)}
          />
          <TextSettingInput
            label="公司地址"
            multiline
            value={text.companyAddress}
            onChange={(value) => updateText('companyAddress', value)}
          />
          <TextSettingInput
            label="电话邮箱"
            value={text.companyContact}
            onChange={(value) => updateText('companyContact', value)}
          />
          <TextSettingInput
            label="单据标题"
            value={text.documentTitle}
            onChange={(value) => updateText('documentTitle', value)}
          />
          <TextSettingInput
            label="发票号标签"
            value={text.invoiceNoLabel}
            onChange={(value) => updateText('invoiceNoLabel', value)}
          />
          <TextSettingInput
            label="日期标签"
            value={text.dateLabel}
            onChange={(value) => updateText('dateLabel', value)}
          />
          <TextSettingInput
            label="合计标签"
            value={text.totalLabel}
            onChange={(value) => updateText('totalLabel', value)}
          />
          <TextSettingInput
            label="金额大写标签"
            value={text.sayLabel}
            onChange={(value) => updateText('sayLabel', value)}
          />
          <TextSettingInput
            label="付款条款标签"
            value={text.paymentTermsLabel}
            onChange={(value) => updateText('paymentTermsLabel', value)}
          />
          <TextSettingInput
            label="价格条款标签"
            value={text.priceTermsLabel}
            onChange={(value) => updateText('priceTermsLabel', value)}
          />
          <TextSettingInput
            label="生产时间标签"
            value={text.productionTimeLabel}
            onChange={(value) => updateText('productionTimeLabel', value)}
          />
          <TextSettingInput
            label="起运港标签"
            value={text.portOfDepartureLabel}
            onChange={(value) => updateText('portOfDepartureLabel', value)}
          />
          <TextSettingInput
            label="目的港标签"
            value={text.portOfDestinationLabel}
            onChange={(value) => updateText('portOfDestinationLabel', value)}
          />
          <TextSettingInput
            label="银行信息标签"
            value={text.bankInformationLabel}
            onChange={(value) => updateText('bankInformationLabel', value)}
          />
        </div>
      </div>

      <div className="editor-section">
        <h3>明细表头</h3>
        <div className="form-grid form-grid-two">
          {(Object.keys(ITEM_COLUMN_LABELS) as ItemColumnKey[]).map((key) => (
            <TextSettingInput
              key={key}
              label={ITEM_COLUMN_LABELS[key]}
              value={text.itemHeaders[key]}
              onChange={(value) => updateItemHeader(key, value)}
            />
          ))}
        </div>
      </div>

      <div className="editor-section">
        <h3>版式设置</h3>
        <div className="form-grid">
          <label className="field-label" htmlFor="page-mode">
            输出模式
          </label>
          <select
            id="page-mode"
            value={layout.pageMode}
            onChange={(event) => updateLayout('pageMode', event.target.value as PageMode)}
          >
            {Object.entries(PAGE_MODE_LABELS).map(([mode, label]) => (
              <option key={mode} value={mode}>
                {label}
              </option>
            ))}
          </select>
        </div>
        <div className="form-grid form-grid-two setting-grid">
          <NumberSettingInput
            label="正文字号 pt"
            min={6}
            max={16}
            step={0.5}
            value={layout.fontSizePt}
            onChange={(value) => updateLayout('fontSizePt', value)}
          />
          <NumberSettingInput
            label="公司标题 pt"
            min={8}
            max={28}
            step={0.5}
            value={layout.headerFontSizePt}
            onChange={(value) => updateLayout('headerFontSizePt', value)}
          />
          <NumberSettingInput
            label="单据标题 pt"
            min={8}
            max={28}
            step={0.5}
            value={layout.titleFontSizePt}
            onChange={(value) => updateLayout('titleFontSizePt', value)}
          />
          <NumberSettingInput
            label="左右边距 mm"
            min={4}
            max={30}
            step={0.5}
            value={layout.pagePaddingXMm}
            onChange={(value) => updateLayout('pagePaddingXMm', value)}
          />
          <NumberSettingInput
            label="上边距 mm"
            min={0}
            max={40}
            step={0.5}
            value={layout.pagePaddingTopMm}
            onChange={(value) => updateLayout('pagePaddingTopMm', value)}
          />
          <NumberSettingInput
            label="下边距 mm"
            min={0}
            max={40}
            step={0.5}
            value={layout.pagePaddingBottomMm}
            onChange={(value) => updateLayout('pagePaddingBottomMm', value)}
          />
          <NumberSettingInput
            label="明细上间距 mm"
            min={0}
            max={30}
            step={0.5}
            value={layout.itemTableGapMm}
            onChange={(value) => updateLayout('itemTableGapMm', value)}
          />
          <NumberSettingInput
            label="汇总上间距 mm"
            min={0}
            max={30}
            step={0.5}
            value={layout.summaryGapMm}
            onChange={(value) => updateLayout('summaryGapMm', value)}
          />
          <NumberSettingInput
            label="银行信息高度 mm"
            min={12}
            max={90}
            step={1}
            value={layout.bankHeightMm}
            onChange={(value) => updateLayout('bankHeightMm', value)}
          />
          <NumberSettingInput
            label="印章上边距 mm"
            min={20}
            max={260}
            step={1}
            value={layout.stampTopMm}
            onChange={(value) => updateLayout('stampTopMm', value)}
          />
          <NumberSettingInput
            label="印章右边距 mm"
            min={0}
            max={80}
            step={1}
            value={layout.stampRightMm}
            onChange={(value) => updateLayout('stampRightMm', value)}
          />
          <NumberSettingInput
            label="印章宽度 mm"
            min={10}
            max={80}
            step={1}
            value={layout.stampWidthMm}
            onChange={(value) => updateLayout('stampWidthMm', value)}
          />
        </div>
      </div>

      <div className="editor-section">
        <div className="panel-heading-row">
          <h3>明细列宽</h3>
          <span className={Math.abs(columnTotal - 100) > 0.5 ? 'column-total-warning' : 'column-total'}>
            合计 {columnTotal.toFixed(1)}%
          </span>
        </div>
        <div className="form-grid form-grid-two setting-grid">
          {(Object.keys(ITEM_COLUMN_LABELS) as ItemColumnKey[]).map((key) => (
            <NumberSettingInput
              key={key}
              label={`${ITEM_COLUMN_LABELS[key]} %`}
              min={3}
              max={70}
              step={0.1}
              value={layout.columnWidths[key]}
              onChange={(value) => updateColumnWidth(key, value)}
            />
          ))}
        </div>
        <p className="hint-text">列宽合计建议保持 100%，也可以临时超出或缩小来试版。</p>
      </div>

      <div className="template-save-state">
        <StatusChip
          label={getDraftTemplateStateLabel(draft, dataSourceSchema)}
          tone={canDraftTemplateRenderAfterSave(draft, dataSourceSchema) ? 'cool' : 'warm'}
        />
        <span>{formatTemplateDate(draft.updatedAt)}</span>
      </div>

      <div className="action-grid action-grid-two panel-actions">
        <button className="action-button" onClick={onCancel} type="button">
          取消
        </button>
        <button className="action-button action-button-accent" onClick={() => onSave(draft)} type="button">
          保存模板
        </button>
      </div>
    </section>
  )
}

function TextSettingInput({
  label,
  multiline = false,
  onChange,
  value,
}: {
  label: string
  multiline?: boolean
  onChange: (value: string) => void
  value: string
}) {
  const id = `setting-${label}`

  return (
    <label className="setting-field" htmlFor={id}>
      <span>{label}</span>
      {multiline ? (
        <textarea id={id} rows={2} value={value} onChange={(event) => onChange(event.target.value)} />
      ) : (
        <input id={id} value={value} onChange={(event) => onChange(event.target.value)} />
      )}
    </label>
  )
}

function DataSourceSelect({
  id,
  onChange,
  options,
  placeholder,
  value,
}: {
  id: string
  onChange: (value: string) => void
  options: string[]
  placeholder: string
  value: string
}) {
  const listId = `${id}-options`

  return (
    <>
      <input
        id={id}
        list={listId}
        placeholder={placeholder}
        value={value}
        onChange={(event) => onChange(event.target.value)}
      />
      <datalist id={listId}>
        {options.map((option) => (
          <option key={option} value={option} />
        ))}
      </datalist>
    </>
  )
}

function NumberSettingInput({
  label,
  max,
  min,
  onChange,
  step,
  value,
}: {
  label: string
  max: number
  min: number
  onChange: (value: number) => void
  step: number
  value: number
}) {
  const id = `setting-${label}`

  return (
    <label className="setting-field" htmlFor={id}>
      <span>{label}</span>
      <input
        id={id}
        max={max}
        min={min}
        step={step}
        type="number"
        value={Number.isFinite(value) ? value : ''}
        onChange={(event) => onChange(Number.parseFloat(event.target.value) || min)}
      />
    </label>
  )
}

function TemplateFieldOverview({ template }: { template: PrintTemplate }) {
  const columnTotal = Object.values(template.printSettings.layout.columnWidths).reduce(
    (total, width) => total + width,
    0,
  )

  return (
    <section className="panel">
      <PanelTitle title="模板字段" />
      <dl className="meta-grid">
        <MetaItem label="单据类型" value={DOCUMENT_KIND_LABELS[template.documentKind]} />
        <MetaItem label="主表" value={template.mainTableName} />
        <MetaItem label="明细表" value={template.itemTableName} />
        <MetaItem label="关联字段" value={template.linkedItemsFieldName} />
        <MetaItem label="输出模式" value={PAGE_MODE_LABELS[template.printSettings.layout.pageMode]} />
        <MetaItem label="字号" value={`${template.printSettings.layout.fontSizePt} pt`} />
        <MetaItem label="列宽合计" value={`${columnTotal.toFixed(1)}%`} />
      </dl>
      <FieldList title="主字段" fields={template.mainFields} />
      <FieldList title="明细字段" fields={template.itemFields} />
      {template.officialTemplate ? <OfficialTemplateFacts template={template} /> : null}
    </section>
  )
}

function OfficialTemplateSummaryPanel({ template }: { template: PrintTemplate }) {
  const officialTemplate = template.officialTemplate
  if (!officialTemplate) {
    return null
  }

  return (
    <div className="editor-section official-template-panel">
      <h3>官方模板解析结果</h3>
      <OfficialTemplateFacts template={template} />
      <p className="hint-text">
        这些字段来自上传的官方模板。主表字段绑定主表，带「/」的字段绑定到动态明细表。
      </p>
    </div>
  )
}

function OfficialTemplateFacts({ template }: { template: PrintTemplate }) {
  const officialTemplate = template.officialTemplate
  if (!officialTemplate) {
    return null
  }

  return (
    <dl className="meta-grid official-template-facts">
      <MetaItem label="来源模板" value={officialTemplate.exportName} />
      <MetaItem label="页面" value={`${officialTemplate.pageCount}`} />
      <MetaItem label="表格" value={`${officialTemplate.tableCount}`} />
      <MetaItem label="动态明细" value={officialTemplate.dynamicRoots.join('、') || '未发现'} />
      <MetaItem label="主表字段" value={`${officialTemplate.mainFieldRefs.length}`} />
      <MetaItem label="明细字段" value={`${officialTemplate.itemFieldRefs.length}`} />
      <MetaItem label="照片/附件" value={`${officialTemplate.attachmentFieldCount}`} />
      <MetaItem label="静态图片" value={`${officialTemplate.staticImageCount}`} />
    </dl>
  )
}

function FieldList({
  fields,
  title,
}: {
  fields: PrintTemplate['mainFields']
  title: string
}) {
  return (
    <div className="field-list-block">
      <h3>{title}</h3>
      {fields.length ? (
        <div className="field-pill-list">
          {fields.map((field) => (
            <span className="field-pill" key={`${field.key}-${field.label}`}>
              {field.label}
            </span>
          ))}
        </div>
      ) : (
        <p className="muted-text">暂未配置字段。</p>
      )}
    </div>
  )
}

function PanelTitle({ title }: { title: string }) {
  return <h2 className="panel-title">{title}</h2>
}

function MetaItem({ label, value }: { label: string; value: string }) {
  return (
    <>
      <dt>{label}</dt>
      <dd>{value || '—'}</dd>
    </>
  )
}

function StatusChip({ label, tone = 'neutral' }: { label: string; tone?: 'neutral' | 'cool' | 'warm' }) {
  return <span className={`status-chip status-chip-${tone}`}>{label}</span>
}

function pdfStatusLabel(status: PdfServiceStatus): string {
  if (status === 'online') {
    return '本地打印可用'
  }

  if (status === 'offline') {
    return '本地打印不可用'
  }

  return '检测本地打印'
}

function buildDesignerPayload(
  template: PrintTemplate,
  snapshot: PiSnapshot | null,
  selectedDesignId?: string,
): PiPrintPayload | null {
  if (!template.officialTemplate) {
    return null
  }

  const snapshotDocuments = snapshot?.payload.documents.filter((document) => document.official) ?? []

  return {
    templateId: template.rendererTemplateId || OFFICIAL_LAYOUT_TEMPLATE_ID,
    templateName: template.name,
    templateSettings: template.printSettings,
    officialTemplate: template.officialTemplate,
    designOverrides: template.designOverrides,
    designMode: true,
    selectedDesignId,
    generatedAt: new Date().toISOString(),
    source: snapshot?.payload.source ?? {
      baseName: '模板编辑样例',
      tableName: template.mainTableName || '未选择主表',
      viewName: '模板编辑台',
    },
    documents: snapshotDocuments.length ? snapshotDocuments : [createDesignerPlaceholderDocument(template)],
  }
}

function createDesignerPlaceholderDocument(template: PrintTemplate): PiPrintPayload['documents'][number] {
  const officialTemplate = template.officialTemplate
  const fields: Record<string, OfficialPrintValue> = {}
  const itemGroups: Record<string, Record<string, OfficialPrintValue>[]> = {}

  officialTemplate?.mainFieldRefs.forEach((fieldRef) => {
    addDesignerValueAlias(fields, fieldRef, { text: `[${fieldRef}]` })
  })

  ;(officialTemplate?.dynamicRoots ?? []).forEach((root) => {
    const row: Record<string, OfficialPrintValue> = {}
    officialTemplate?.itemFieldRefs
      .filter((fieldRef) => fieldRef === root || fieldRef.startsWith(`${root}/`))
      .forEach((fieldRef) => {
        const leaf = getDesignerLeafFieldName(fieldRef)
        addDesignerValueAlias(row, fieldRef, { text: `[${leaf}]` }, root)
      })
    itemGroups[root] = [row]
  })

  return {
    recordId: 'designer-placeholder',
    title: template.name,
    fields: {
      customerInvoiceTitle: '',
      invoiceNo: template.name,
      invoiceDate: '',
      totalWithCurrency: '',
      sayAmount: '',
      paymentTerms: '',
      priceTerms: '',
      productionTime: '',
      portOfDeparture: '',
      portOfDestination: '',
      bankInformation: '',
    },
    items: [],
    official: {
      fields,
      itemGroups,
    },
  }
}

function addDesignerValueAlias(
  target: Record<string, OfficialPrintValue>,
  fieldRef: string,
  value: OfficialPrintValue,
  root?: string,
) {
  const normalized = fieldRef.replaceAll('.', '/')
  const leaf = getDesignerLeafFieldName(normalized)
  const stripped = root && normalized.startsWith(`${root}/`) ? normalized.slice(root.length + 1) : normalized
  target[normalized] = value
  target[leaf] = value
  target[stripped] = value
}

function getDesignerLeafFieldName(fieldRef: string): string {
  return fieldRef.split('/').filter(Boolean).at(-1) || fieldRef
}

function collectOfficialTables(template: PrintTemplate): DesignerTableInfo[] {
  const content = template.officialTemplate?.content as
    | { document?: { pages?: { rows?: { columns?: { blocks?: unknown[] }[] }[] }[] } }
    | undefined
  const tables: DesignerTableInfo[] = []

  content?.document?.pages?.forEach((page, pageIndex) => {
    page.rows?.forEach((row, rowIndex) => {
      row.columns?.forEach((column, columnIndex) => {
        column.blocks?.forEach((block, blockIndex) => {
          if (!block || typeof block !== 'object' || !('table' in block)) {
            return
          }

          const table = (block as { table?: { columns?: { width?: number }[] } }).table
          if (!table?.columns?.length) {
            return
          }

          const id = `table:p${pageIndex}-r${rowIndex}-c${columnIndex}-b${blockIndex}`
          tables.push({
            id,
            label: `第 ${tables.length + 1} 个表格`,
            columnWidths: table.columns.map((tableColumn) => tableColumn.width ?? 100 / table.columns!.length),
          })
        })
      })
    })
  })

  return tables
}

function collectOfficialImages(template: PrintTemplate): DesignerImageInfo[] {
  const content = template.officialTemplate?.content as
    | { document?: { pages?: { rows?: { columns?: { blocks?: unknown[] }[] }[] }[] } }
    | undefined
  const images: DesignerImageInfo[] = []

  content?.document?.pages?.forEach((page, pageIndex) => {
    page.rows?.forEach((row, rowIndex) => {
      row.columns?.forEach((column, columnIndex) => {
        column.blocks?.forEach((block, blockIndex) => {
          if (!isOfficialImageBlock(block)) {
            return
          }

          const id = `image:p${pageIndex}-r${rowIndex}-c${columnIndex}-b${blockIndex}`
          const uploadedAsset = template.designOverrides?.staticImages?.[id]

          images.push({
            id,
            label: `第 ${images.length + 1} 张图片`,
            fileName: uploadedAsset?.fileName,
            hasSource: Boolean(uploadedAsset?.dataUrl),
            offsetXMm: pxToMmForDesigner(block.position?.x ?? 0),
            offsetYMm: pxToMmForDesigner(block.position?.y ?? 0),
            widthMm: pxToMmForDesigner(block.width ?? 120),
          })
        })
      })
    })
  })

  return images
}

function isOfficialImageBlock(
  block: unknown,
): block is {
  type?: number
  width?: number
  position?: { x?: number; y?: number }
  imageConfig?: { file?: { url?: string } }
} {
  return Boolean(
    block &&
      typeof block === 'object' &&
      ('imageConfig' in block || ('type' in block && (block as { type?: number }).type === 9)),
  )
}

function pxToMmForDesigner(value: number): number {
  return Number.parseFloat((value * 0.264583).toFixed(2))
}

function getTableIdFromDesignId(designId: string): string {
  if (designId.startsWith('table:')) {
    return designId
  }

  if (designId.startsWith('cell:')) {
    return `table:${designId.slice('cell:'.length).replace(/-row\d+-col\d+$/, '')}`
  }

  return ''
}

function buildPayloadForTemplate(
  payload: PiPrintPayload | null,
  template: PrintTemplate,
): PiPrintPayload | null {
  if (!payload || !template.rendererTemplateId || template.status !== 'ready') {
    return null
  }

  return {
    ...payload,
    templateId: template.rendererTemplateId,
    templateName: template.name,
    templateSettings: template.printSettings,
    officialTemplate: template.officialTemplate,
    designOverrides: template.designOverrides,
  }
}

// 本地测试版：字段为空、金额没填或没有关联明细时只提醒，不再阻止打印/导出。
const EMPTY_DATA_ISSUE_CODES = new Set([
  'missing-total',
  'no-items',
  'official-main-field-empty',
  'official-no-items',
])

function relaxEmptyDataIssue(issue: ValidationIssue): ValidationIssue {
  if (issue.severity !== 'blocker' || !EMPTY_DATA_ISSUE_CODES.has(issue.code)) {
    return issue
  }

  const message = issue.message.replace(/，?不能生成[^。]*。?$/, '。').replace(/。?$/, '。')
  return { ...issue, severity: 'warning', message: `${message}仍可打印，空白处会留空。` }
}

function getTemplateIssues(
  template: PrintTemplate,
  requiresTemplateSelection = false,
  schema?: DataSourceSchema | null,
): ValidationIssue[] {
  if (requiresTemplateSelection) {
    return [
      {
        severity: 'blocker',
        code: 'template-selection-required',
        message:
          '你之前使用的内置模板已从列表精简。请到“模板管理”导入旧版模板文件，或明确选择系统测试模板后再打印。',
      },
    ]
  }

  if (template.officialTemplate) {
    const missingStaticImageCount = getMissingStaticTemplateImageCount(template)
    if (missingStaticImageCount) {
      return [
        {
          severity: 'blocker',
          code: 'template-static-images-incomplete',
          message: `模板「${template.name}」还有 ${missingStaticImageCount} 张固定图片待上传。请点“修改”，从本机选择 Logo、印章等图片后再保存。`,
        },
      ]
    }

    const missingBindings = getMissingTemplateDataSourceBindings(template, schema)
    if (missingBindings.length) {
      const schemaUnavailable = missingBindings.includes(DATA_SOURCE_CONFIRMATION_LABEL)
      return [
        {
          severity: 'blocker',
          code: 'template-data-source-incomplete',
          message: schemaUnavailable
            ? `模板「${template.name}」的排版样式已经保留，但尚未通过当前 Base 的数据源验证。请等待字段结构读取完成，或点“修改”重新确认。`
            : `模板「${template.name}」的排版样式已经导入，还差：${missingBindings.join('、')}。请点“修改”补齐后再选择记录。`,
        },
      ]
    }

    if (template.status !== 'ready') {
      return [
        {
          severity: 'blocker',
          code: 'template-save-required',
          message: `模板「${template.name}」的排版样式和数据源已经就绪。请点“修改”检查后，再点“保存并使用”。`,
        },
      ]
    }
  }

  if (template.status === 'ready' && template.rendererTemplateId) {
    return []
  }

  return [
    {
      severity: 'blocker',
      code: 'template-not-renderable',
      message: `模板「${template.name}」已保存，但还没有接入 PDF 版式。`,
    },
  ]
}

function canDraftTemplateRenderAfterSave(
  template: PrintTemplate,
  schema?: DataSourceSchema | null,
): boolean {
  if (
    template.officialTemplate &&
    getMissingStaticTemplateImageCount(template) === 0 &&
    getMissingTemplateDataSourceBindings(template, schema).length === 0
  ) {
    return true
  }

  return Boolean(
    (template.rendererTemplateId === PROFORMA_INVOICE_TEMPLATE_ID &&
      template.documentKind === 'proforma-invoice') ||
      (template.rendererTemplateId === COMMERCIAL_INVOICE_TEMPLATE_ID &&
        template.documentKind === 'commercial-invoice') ||
      (template.rendererTemplateId === PACKING_LIST_TEMPLATE_ID && template.documentKind === 'packing-list'),
  )
}

function getMissingTemplateDataSourceBindings(
  template: PrintTemplate,
  schema?: DataSourceSchema | null,
): string[] {
  const missing = new Set<string>()
  const mainTableName =
    typeof template.mainTableName === 'string' ? template.mainTableName.trim() : ''
  const itemTableName =
    typeof template.itemTableName === 'string' ? template.itemTableName.trim() : ''
  const linkedItemsFieldName =
    typeof template.linkedItemsFieldName === 'string'
      ? template.linkedItemsFieldName.trim()
      : ''

  if (!mainTableName) {
    missing.add('主表')
  }
  if (!itemTableName) {
    missing.add('明细表')
  }
  if (!linkedItemsFieldName) {
    missing.add('关联字段')
  }

  if (schema === undefined) {
    return [...missing]
  }

  if (!schema) {
    missing.add(DATA_SOURCE_CONFIRMATION_LABEL)
    return [...missing]
  }

  const mainTable = schema.tables.find((table) => table.name === mainTableName)
  const itemTable = schema.tables.find((table) => table.name === itemTableName)
  if (mainTableName && !mainTable) {
    missing.add('主表')
  }
  if (itemTableName && !itemTable) {
    missing.add('明细表')
  }

  if (mainTable && linkedItemsFieldName) {
    const linkedField = mainTable.fields.find(
      (field) => field.name === linkedItemsFieldName,
    )
    const linkedTable = linkedField?.linkedTableId
      ? schema.tables.find((table) => table.id === linkedField.linkedTableId)
      : undefined
    if (!linkedField?.linkedTableId || !linkedTable) {
      missing.add('关联字段')
    } else if (!itemTable || linkedTable.id !== itemTable.id) {
      missing.add('明细表')
    }
  }

  return [...missing]
}

function suggestImportedTemplateBindings(
  template: PrintTemplate,
  schema: DataSourceSchema | null,
  preferredMainTableName?: string,
  ...fallbackTemplates: PrintTemplate[]
): PrintTemplate {
  if (!template.officialTemplate) {
    return template
  }

  if (!schema) {
    return {
      ...template,
      rendererTemplateId: OFFICIAL_LAYOUT_TEMPLATE_ID,
      status: 'draft',
    }
  }

  const tables = schema.tables
  const tableByName = new Map(tables.map((table) => [table.name, table]))
  const tableById = new Map(tables.map((table) => [table.id, table]))
  const firstAvailableTableName = (names: Array<string | undefined>) =>
    names.find((name): name is string => Boolean(name && tableByName.has(name))) ?? ''

  const originalMainTableName = template.mainTableName
  const originalItemTableName = template.itemTableName
  const originalLinkedItemsFieldName = template.linkedItemsFieldName
  // Only bind a table that really owns the template's link field. Falling back to
  // the active table or another template's table bound purchase templates to the
  // PI table and left them stuck as drafts.
  const requiredLinkFieldName = template.officialTemplate.dynamicRoots[0] ?? ''
  const ownsLinkField = (tableName: string | undefined) => {
    const table = tableName ? tableByName.get(tableName) : undefined
    return Boolean(
      table &&
        (!requiredLinkFieldName ||
          table.fields.some(
            (field) =>
              field.name === requiredLinkFieldName &&
              Boolean(field.linkedTableId && tableById.has(field.linkedTableId)),
          )),
    )
  }
  const mainTableName = originalMainTableName.trim()
    ? originalMainTableName
    : firstAvailableTableName(
        [preferredMainTableName, schema.activeTableName, ...fallbackTemplates.map((candidate) => candidate.mainTableName)]
          .filter(ownsLinkField),
      )
  const mainTable = tableByName.get(mainTableName.trim())
  const linkedFieldCandidates = [...template.officialTemplate.dynamicRoots]
  const inferredLinkedField = mainTable?.fields.find(
    (field) => linkedFieldCandidates.includes(field.name) && Boolean(
      field.linkedTableId && tableById.has(field.linkedTableId),
    ),
  )
  const linkedItemsFieldName = originalLinkedItemsFieldName.trim()
    ? originalLinkedItemsFieldName
    : inferredLinkedField?.name ?? ''
  const linkedField = mainTable?.fields.find(
    (field) => field.name === linkedItemsFieldName.trim(),
  )
  const linkedItemTableName = linkedField?.linkedTableId
    ? tableById.get(linkedField.linkedTableId)?.name
    : undefined
  const itemTableName = originalItemTableName.trim()
    ? originalItemTableName
    : linkedItemTableName ?? ''
  const missingBindings = getMissingTemplateDataSourceBindings({
    ...template,
    mainTableName,
    itemTableName,
    linkedItemsFieldName,
  }, schema)

  return {
    ...template,
    mainTableName,
    itemTableName,
    linkedItemsFieldName,
    rendererTemplateId: OFFICIAL_LAYOUT_TEMPLATE_ID,
    status:
      missingBindings.length || getMissingStaticTemplateImageCount(template)
        ? 'draft'
        : 'ready',
  }
}

function getDraftTemplateStateLabel(
  template: PrintTemplate,
  schema?: DataSourceSchema | null,
): string {
  if (template.status === 'ready' && getMissingStaticTemplateImageCount(template) === 0) {
    return '可打印'
  }

  if (canDraftTemplateRenderAfterSave(template, schema)) {
    return '保存后可打印'
  }

  return '草稿'
}

function isTemplateReadyToUse(template: PrintTemplate): boolean {
  return template.status === 'ready' && getMissingStaticTemplateImageCount(template) === 0
}

function formatTemplateDate(value: string): string {
  const date = new Date(value)
  if (Number.isNaN(date.getTime())) {
    return '未保存'
  }

  return date.toLocaleString('zh-CN', {
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
  })
}

async function prepareStaticTemplateImage(file: File): Promise<TemplateStaticImageAsset> {
  const acceptedMimeType = inferStaticTemplateImageMimeType(file)
  if (!acceptedMimeType) {
    throw new Error('请选择 PNG、JPEG 或 WebP 图片；不支持 SVG、GIF 和 HEIC。')
  }
  if (!file.size) {
    throw new Error('选择的图片是空文件。')
  }
  if (file.size > MAX_STATIC_TEMPLATE_IMAGE_FILE_BYTES) {
    throw new Error('原始图片不能超过 5 MB，请压缩后重试。')
  }

  const image = await decodeLocalImage(file)
  const pixels = image.naturalWidth * image.naturalHeight
  if (!image.naturalWidth || !image.naturalHeight || pixels > MAX_STATIC_TEMPLATE_IMAGE_PIXELS) {
    throw new Error('图片尺寸过大，宽高像素总量不能超过 400 万。')
  }

  const attempts: Array<{ maxDimension: number; mimeType: TemplateStaticImageAsset['mimeType']; quality: number }> = [
    { maxDimension: 1600, mimeType: acceptedMimeType, quality: 0.9 },
    { maxDimension: 1280, mimeType: 'image/webp', quality: 0.86 },
    { maxDimension: 960, mimeType: 'image/webp', quality: 0.78 },
  ]

  for (const attempt of attempts) {
    const blob = await renderLocalImageBlob(image, attempt.maxDimension, attempt.mimeType, attempt.quality)
    if (blob.size <= MAX_STATIC_TEMPLATE_IMAGE_STORED_BYTES) {
      return {
        dataUrl: await blobToDataUrl(blob),
        fileName: sanitizeLocalImageFileName(file.name),
        mimeType: attempt.mimeType,
        byteSize: blob.size,
      }
    }
  }

  throw new Error('图片压缩后仍然过大，请换一张内容更简单或尺寸更小的图片。')
}

function inferStaticTemplateImageMimeType(file: File): TemplateStaticImageAsset['mimeType'] | null {
  const mimeType = file.type.toLowerCase()
  if (mimeType === 'image/jpeg' || mimeType === 'image/png' || mimeType === 'image/webp') {
    return mimeType
  }

  const extension = file.name.toLowerCase().split('.').at(-1)
  if (extension === 'jpg' || extension === 'jpeg') return 'image/jpeg'
  if (extension === 'png') return 'image/png'
  if (extension === 'webp') return 'image/webp'
  return null
}

function decodeLocalImage(file: File): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const objectUrl = URL.createObjectURL(file)
    const image = new Image()
    image.onload = () => {
      URL.revokeObjectURL(objectUrl)
      resolve(image)
    }
    image.onerror = () => {
      URL.revokeObjectURL(objectUrl)
      reject(new Error('这不是可读取的图片文件，请重新选择。'))
    }
    image.src = objectUrl
  })
}

function renderLocalImageBlob(
  image: HTMLImageElement,
  maxDimension: number,
  mimeType: TemplateStaticImageAsset['mimeType'],
  quality: number,
): Promise<Blob> {
  const scale = Math.min(1, maxDimension / Math.max(image.naturalWidth, image.naturalHeight))
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.round(image.naturalWidth * scale))
  canvas.height = Math.max(1, Math.round(image.naturalHeight * scale))
  const context = canvas.getContext('2d')
  if (!context) {
    throw new Error('浏览器无法处理这张图片，请更换图片后重试。')
  }
  context.drawImage(image, 0, 0, canvas.width, canvas.height)

  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (blob) => {
        canvas.width = 1
        canvas.height = 1
        if (blob) resolve(blob)
        else reject(new Error('浏览器无法压缩这张图片，请更换图片后重试。'))
      },
      mimeType,
      quality,
    )
  })
}

function blobToDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = () => {
      if (typeof reader.result === 'string') resolve(reader.result)
      else reject(new Error('图片读取失败，请重新选择。'))
    }
    reader.onerror = () => reject(new Error('图片读取失败，请重新选择。'))
    reader.readAsDataURL(blob)
  })
}

function sanitizeLocalImageFileName(fileName: string): string {
  const safeName = Array.from(fileName)
    .filter((character) => character >= ' ' && character !== '\u007f')
    .join('')
  return safeName.trim().slice(0, 120) || '模板图片'
}

function withTimeout<T>(promise: Promise<T>, timeoutMs: number): Promise<T> {
  return new Promise((resolve, reject) => {
    const timeout = window.setTimeout(() => {
      reject(new Error('飞书容器连接超时，已切换到本地样例。'))
    }, timeoutMs)

    promise.then(
      (value) => {
        window.clearTimeout(timeout)
        resolve(value)
      },
      (error: unknown) => {
        window.clearTimeout(timeout)
        reject(error)
      },
    )
  })
}

function createDiagnosticEvent(
  level: DiagnosticEvent['level'],
  message: string,
  detail?: string,
): DiagnosticEvent {
  return {
    id: `${Date.now()}-${Math.random().toString(16).slice(2)}`,
    level,
    message,
    detail,
    createdAt: new Date().toLocaleString('zh-CN', {
      hour12: false,
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
    }),
  }
}

function collectRuntimeInfo(): RuntimeInfo {
  return {
    href: window.location.href,
    protocol: window.location.protocol,
    userAgent: window.navigator.userAgent,
    language: window.navigator.language,
    viewport: `${window.innerWidth} x ${window.innerHeight}`,
    secureContext: window.isSecureContext,
    inIframe: window.self !== window.top,
  }
}

function isChromeExtensionRuntime(): boolean {
  return (
    import.meta.env.MODE === 'chrome' ||
    (typeof window !== 'undefined' && window.location.protocol === 'chrome-extension:')
  )
}

function getDataSourceLabel(source?: PiSnapshot['context']['source']): string {
  if (source === 'feishu') {
    return '飞书数据'
  }

  if (source === 'local') {
    return '本地导入'
  }

  if (source === 'mock') {
    return '本地样例'
  }

  return '尚未读取'
}

const HOST_STORAGE_LABELS = {
  checking: '正在读取飞书里保存的模板…',
  ready: '模板保存在飞书（刷新、换电脑都在）',
  saving: '正在保存到飞书…',
  saved: '已保存到飞书',
  error: '同步飞书失败，请先备份模板',
  unavailable: '模板只保存在本机浏览器，建议定期备份',
} as const

function shouldUseDemoData(): boolean {
  if (import.meta.env.DEV) {
    return true
  }

  return new URLSearchParams(window.location.search).get('demo') === '1'
}

function formatUnknownError(error: unknown): string {
  if (error instanceof Error) {
    return [error.message, error.stack].filter(Boolean).join('\n')
  }

  if (typeof error === 'string') {
    return error
  }

  try {
    return JSON.stringify(error)
  } catch {
    return '未知错误'
  }
}

class AppErrorBoundary extends Component<{ children: ReactNode }, { error: Error | null }> {
  state: { error: Error | null } = { error: null }

  static getDerivedStateFromError(error: Error) {
    return { error }
  }

  componentDidCatch(error: Error) {
    console.error('Print plugin crashed', error)
  }

  render() {
    if (!this.state.error) {
      return this.props.children
    }

    const runtimeInfo = collectRuntimeInfo()

    return (
      <main className="fatal-diagnostics">
        <section className="panel diagnostics-panel">
          <p className="eyebrow">Bitable Print</p>
          <h1>插件加载异常</h1>
          <p>页面已经打开，但客户端脚本运行失败。请把下面错误信息截图发给我们排查。</p>
          <dl className="meta-grid diagnostics-grid">
            <MetaItem label="错误" value={this.state.error.message} />
            <MetaItem label="页面地址" value={runtimeInfo.href} />
            <MetaItem label="协议" value={runtimeInfo.protocol} />
            <MetaItem label="安全上下文" value={runtimeInfo.secureContext ? '是' : '否'} />
            <MetaItem label="嵌入页面" value={runtimeInfo.inIframe ? '是' : '否'} />
            <MetaItem label="窗口大小" value={runtimeInfo.viewport} />
          </dl>
          <details className="diagnostic-details" open>
            <summary>错误详情</summary>
            <pre>{this.state.error.stack || this.state.error.message}</pre>
          </details>
          <details className="diagnostic-details">
            <summary>浏览器信息</summary>
            <p>{runtimeInfo.userAgent}</p>
          </details>
        </section>
      </main>
    )
  }
}

function AppRoot() {
  return (
    <AppErrorBoundary>
      <App />
    </AppErrorBoundary>
  )
}

export default AppRoot
