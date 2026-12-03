import { isOriginalTemplateImageUrl } from './templateImages'
import { DEFAULT_TEST_TEMPLATE, LINKED_ITEMS_FIELD_NAME, TEMPLATE_REGISTRY } from './piConfig'
import { getMissingStaticTemplateImageCount } from './designerTemplate'
import { clonePrintSettings } from './templateDefaults'
import {
  COMMERCIAL_INVOICE_TEMPLATE_ID,
  OFFICIAL_LAYOUT_TEMPLATE_ID,
  PACKING_LIST_TEMPLATE_ID,
  PROFORMA_INVOICE_TEMPLATE_ID,
  PURCHASE_ORDER_TEMPLATE_ID,
  type DocumentKind,
  type PrintTemplate,
} from './types'

const STORAGE_KEY = 'feishu-bitable-print-template-workspace-v1'
const MAX_STORED_WORKSPACE_CHARACTERS = 3 * 1024 * 1024
const RETIRED_BUILT_IN_TEMPLATE_IDS = new Set<string>([
  COMMERCIAL_INVOICE_TEMPLATE_ID,
  PACKING_LIST_TEMPLATE_ID,
  PURCHASE_ORDER_TEMPLATE_ID,
])

export type TemplateWorkspace = {
  activeTemplateId: string
  customTemplates: PrintTemplate[]
  retiredActiveTemplateId?: string
  recoveredOfficialRendererTemplateIds?: string[]
  /** 已删除模板的记录（模板 id → 删除时间）。多台电脑合并时，删掉的模板不会再被别的电脑的缓存加回来。 */
  deletedTemplates?: Record<string, number>
}

type StoredWorkspace = Partial<TemplateWorkspace>

export const TEMPLATE_WORKSPACE_STORAGE_KEY = STORAGE_KEY

export function readLocalWorkspaceText(): string | null {
  try {
    return window.localStorage.getItem(STORAGE_KEY)
  } catch {
    return null
  }
}

export function getWorkspaceSavedAt(serialized: string | null | undefined): number {
  if (!serialized) return 0
  try {
    const parsed = JSON.parse(serialized) as { savedAt?: unknown }
    return typeof parsed.savedAt === 'number' ? parsed.savedAt : 0
  } catch {
    return 0
  }
}

export function countWorkspaceTemplates(serialized: string | null | undefined): number {
  if (!serialized) return 0
  try {
    const parsed = JSON.parse(serialized) as StoredWorkspace
    return Array.isArray(parsed.customTemplates) ? parsed.customTemplates.length : 0
  } catch {
    return 0
  }
}

export function loadTemplateWorkspace(serializedOverride?: string | null): TemplateWorkspace {
  const fallback = createFallbackWorkspace()

  try {
    const stored = serializedOverride ?? readLocalWorkspaceText()
    if (!stored) {
      return fallback
    }

    const parsed = JSON.parse(stored) as StoredWorkspace
    const storedCustomTemplates = Array.isArray(parsed.customTemplates)
      ? parsed.customTemplates.filter(isCustomTemplate)
      : []
    let removedStoredStaticImageSources = false
    storedCustomTemplates.forEach((template) => {
      if (
        template.officialTemplate &&
        clearOfficialStaticImageSources(template.officialTemplate.content)
      ) {
        removedStoredStaticImageSources = true
      }
    })
    if (removedStoredStaticImageSources) {
      try {
        window.localStorage.setItem(STORAGE_KEY, JSON.stringify(parsed))
      } catch {
        // The sanitized in-memory copy remains safe to use. A later successful save retries cleanup.
      }
    }
    const recoveredOfficialRendererTemplateIds = storedCustomTemplates
      .filter(
        (template) =>
          Boolean(template.officialTemplate) &&
          template.rendererTemplateId !== OFFICIAL_LAYOUT_TEMPLATE_ID,
      )
      .map((template) => template.id)
    const recoveredOfficialRendererTemplateIdSet = new Set(recoveredOfficialRendererTemplateIds)
    const customTemplates = storedCustomTemplates.map((template) =>
      hydrateTemplate(template, recoveredOfficialRendererTemplateIdSet.has(template.id)),
    )
    const storedActiveTemplateId =
      typeof parsed.activeTemplateId === 'string' ? parsed.activeTemplateId : ''
    const hasStoredTemplate = Boolean(
      storedActiveTemplateId && findTemplate(storedActiveTemplateId, customTemplates),
    )
    const storedRetiredActiveTemplateId =
      typeof parsed.retiredActiveTemplateId === 'string' &&
      RETIRED_BUILT_IN_TEMPLATE_IDS.has(parsed.retiredActiveTemplateId)
        ? parsed.retiredActiveTemplateId
        : undefined
    const retiredActiveTemplateId =
      storedRetiredActiveTemplateId ??
      (!hasStoredTemplate && RETIRED_BUILT_IN_TEMPLATE_IDS.has(storedActiveTemplateId)
        ? storedActiveTemplateId
        : undefined)

    const deletedTemplates = parseDeletedTemplates(parsed.deletedTemplates)
    return {
      activeTemplateId: hasStoredTemplate ? storedActiveTemplateId : fallback.activeTemplateId,
      customTemplates: deletedTemplates
        ? customTemplates.filter((template) => !isDeletedAfterEdit(template, deletedTemplates))
        : customTemplates,
      deletedTemplates,
      retiredActiveTemplateId,
      recoveredOfficialRendererTemplateIds: recoveredOfficialRendererTemplateIds.length
        ? recoveredOfficialRendererTemplateIds
        : undefined,
    }
  } catch {
    return fallback
  }
}

export function serializeTemplateWorkspace(workspace: TemplateWorkspace): string {
  return JSON.stringify({
    activeTemplateId: workspace.activeTemplateId,
    customTemplates: workspace.customTemplates,
    retiredActiveTemplateId: workspace.retiredActiveTemplateId,
    deletedTemplates: workspace.deletedTemplates,
    savedAt: Date.now(),
  })
}

/**
 * Combines the Feishu-hosted workspace with the browser cache without dropping
 * templates that only exist on one side. For the same template id, the newest
 * template edit wins. The preferred workspace controls the active template.
 */
export function mergeTemplateWorkspaces(
  preferred: TemplateWorkspace,
  fallback: TemplateWorkspace,
): TemplateWorkspace {
  const byId = new Map<string, PrintTemplate>()
  const orderedIds: string[] = []
  const deletedTemplates = combineDeletedTemplates(preferred.deletedTemplates, fallback.deletedTemplates)
  for (const template of [...preferred.customTemplates, ...fallback.customTemplates]) {
    if (deletedTemplates && isDeletedAfterEdit(template, deletedTemplates)) continue
    const current = byId.get(template.id)
    if (!current) {
      byId.set(template.id, template)
      orderedIds.push(template.id)
      continue
    }
    const currentUpdatedAt = Date.parse(current.updatedAt)
    const candidateUpdatedAt = Date.parse(template.updatedAt)
    if (
      Number.isFinite(candidateUpdatedAt) &&
      (!Number.isFinite(currentUpdatedAt) || candidateUpdatedAt > currentUpdatedAt)
    ) {
      byId.set(template.id, template)
    }
  }
  const customTemplates = orderedIds.flatMap((id) => {
    const template = byId.get(id)
    return template ? [template] : []
  })
  const activeTemplateId = findTemplate(preferred.activeTemplateId, customTemplates)
    ? preferred.activeTemplateId
    : findTemplate(fallback.activeTemplateId, customTemplates)
      ? fallback.activeTemplateId
      : DEFAULT_TEST_TEMPLATE.id

  return {
    activeTemplateId,
    customTemplates,
    deletedTemplates,
    retiredActiveTemplateId:
      preferred.retiredActiveTemplateId ?? fallback.retiredActiveTemplateId,
    recoveredOfficialRendererTemplateIds: Array.from(
      new Set([
        ...(preferred.recoveredOfficialRendererTemplateIds ?? []),
        ...(fallback.recoveredOfficialRendererTemplateIds ?? []),
      ]),
    ),
  }
}

/**
 * Writes the workspace to the browser cache and returns the serialized text so the
 * caller can also persist it to the Feishu host (bitable.bridge.setData). Inside the
 * Feishu iframe, localStorage is not reliable across reloads, so a localStorage
 * failure is only fatal when `requireLocal` is true (no host storage available).
 */
export function saveTemplateWorkspace(
  workspace: TemplateWorkspace,
  options: { requireLocal?: boolean } = {},
): string {
  const serialized = serializeTemplateWorkspace(workspace)
  const storedWorkspace = readLocalWorkspaceText()
  const isReducingOversizedWorkspace = Boolean(
    storedWorkspace && serialized.length < storedWorkspace.length,
  )
  if (
    serialized.length > MAX_STORED_WORKSPACE_CHARACTERS &&
    !isReducingOversizedWorkspace
  ) {
    throw new Error('模板和本地图片合计过大。请删除不再使用的模板，或换用更小的图片。')
  }
  try {
    window.localStorage.setItem(STORAGE_KEY, serialized)
  } catch (error) {
    if (options.requireLocal ?? true) {
      throw error
    }
  }
  return serialized
}

export function removeCustomTemplate(
  workspace: TemplateWorkspace,
  templateId: string,
): TemplateWorkspace {
  const template = workspace.customTemplates.find((current) => current.id === templateId)
  if (!template || template.isBuiltIn) {
    return workspace
  }

  const customTemplates = workspace.customTemplates.filter((current) => current.id !== templateId)
  const activeTemplateId =
    workspace.activeTemplateId === templateId
      ? DEFAULT_TEST_TEMPLATE.id
      : workspace.activeTemplateId

  return {
    ...workspace,
    deletedTemplates: { ...(workspace.deletedTemplates ?? {}), [templateId]: Date.now() },
    activeTemplateId,
    customTemplates,
  }
}

export function mergeTemplates(customTemplates: PrintTemplate[]): PrintTemplate[] {
  return [...TEMPLATE_REGISTRY, ...customTemplates]
}

export function appendImportedTemplates(
  workspace: TemplateWorkspace,
  candidates: PrintTemplate[],
): { workspace: TemplateWorkspace; importedTemplates: PrintTemplate[] } {
  const usedIds = new Set(
    mergeTemplates(workspace.customTemplates).map((template) => template.id),
  )
  const usedNames = new Set(
    mergeTemplates(workspace.customTemplates).map((template) => normalizeTemplateName(template.name)),
  )
  const importedTemplates = candidates.map((candidate) => {
    const name = makeUniqueTemplateName(candidate.name, usedNames)
    const id = makeUniqueTemplateId(candidate.documentKind, usedIds)
    const now = new Date().toISOString()
    const importedTemplate: PrintTemplate = {
      ...candidate,
      id,
      name,
      status: candidate.status,
      isBuiltIn: false,
      officialTemplate: cloneOfficialTemplate(candidate.officialTemplate),
      designOverrides: cloneDesignOverrides(candidate.designOverrides),
      printSettings: clonePrintSettings(candidate.printSettings),
      createdAt: now,
      updatedAt: now,
    }

    usedIds.add(id)
    usedNames.add(normalizeTemplateName(name))
    return importedTemplate
  })

  return {
    workspace: {
      ...workspace,
      customTemplates: [...workspace.customTemplates, ...importedTemplates],
    },
    importedTemplates,
  }
}

export function createBlankTemplate(): PrintTemplate {
  const now = new Date().toISOString()

  return {
    id: makeTemplateId('custom-template'),
    name: '新单据模板',
    documentKind: 'commercial-invoice',
    description: '',
    status: 'draft',
    isBuiltIn: false,
    mainTableName: '',
    itemTableName: '',
    linkedItemsFieldName: LINKED_ITEMS_FIELD_NAME,
    mainFields: [],
    itemFields: [],
    printSettings: clonePrintSettings(),
    createdAt: now,
    updatedAt: now,
  }
}

export function copyTemplate(template: PrintTemplate): PrintTemplate {
  const now = new Date().toISOString()

  return {
    ...template,
    id: makeTemplateId(template.documentKind),
    name: `${template.name} 副本`,
    isBuiltIn: false,
    officialTemplate: cloneOfficialTemplate(template.officialTemplate),
    designOverrides: cloneDesignOverrides(template.designOverrides),
    printSettings: clonePrintSettings(template.printSettings),
    createdAt: now,
    updatedAt: now,
  }
}

export function normalizeTemplateForSave(template: PrintTemplate): PrintTemplate {
  const now = new Date().toISOString()
  const name = template.name.trim() || '未命名单据模板'
  const documentKind: DocumentKind = template.documentKind
  const hasOfficialTemplate = Boolean(template.officialTemplate)
  const canUseOfficialRenderer =
    hasOfficialTemplate &&
    hasCompleteDataSourceBinding(template) &&
    getMissingStaticTemplateImageCount(template) === 0
  const canUseExistingRenderer =
    (template.rendererTemplateId === PROFORMA_INVOICE_TEMPLATE_ID && documentKind === 'proforma-invoice') ||
    (template.rendererTemplateId === COMMERCIAL_INVOICE_TEMPLATE_ID && documentKind === 'commercial-invoice') ||
    (template.rendererTemplateId === PACKING_LIST_TEMPLATE_ID && documentKind === 'packing-list')
  const canRender = canUseOfficialRenderer || canUseExistingRenderer
  const rendererTemplateId = hasOfficialTemplate
    ? OFFICIAL_LAYOUT_TEMPLATE_ID
    : canUseExistingRenderer
      ? template.rendererTemplateId
      : undefined

  return {
    ...template,
    name,
    documentKind,
    description: template.description.trim(),
    isBuiltIn: false,
    rendererTemplateId,
    status: canRender ? 'ready' : 'draft',
    mainTableName: template.mainTableName.trim(),
    itemTableName: template.itemTableName.trim(),
    linkedItemsFieldName:
      template.linkedItemsFieldName.trim() ||
      (hasOfficialTemplate ? '' : LINKED_ITEMS_FIELD_NAME),
    officialTemplate: cloneOfficialTemplate(template.officialTemplate),
    designOverrides: cloneDesignOverrides(template.designOverrides),
    printSettings: clonePrintSettings(template.printSettings),
    updatedAt: now,
  }
}

function hydrateTemplate(template: PrintTemplate, requiresSchemaValidation = false): PrintTemplate {
  const officialTemplate = cloneOfficialTemplate(template.officialTemplate)
  const hydratedTemplate = {
    ...template,
    officialTemplate,
    designOverrides: cloneDesignOverrides(template.designOverrides),
    printSettings: clonePrintSettings(template.printSettings),
  }
  const hasPendingStaticImages = getMissingStaticTemplateImageCount(hydratedTemplate) > 0
  return {
    ...hydratedTemplate,
    status: officialTemplate
      ? requiresSchemaValidation || hasPendingStaticImages
        ? 'draft'
        : template.status
      : template.status,
    rendererTemplateId: officialTemplate
      ? OFFICIAL_LAYOUT_TEMPLATE_ID
      : template.rendererTemplateId,
  }
}

function hasCompleteDataSourceBinding(template: PrintTemplate): boolean {
  return Boolean(
    typeof template.mainTableName === 'string' &&
      template.mainTableName.trim() &&
      typeof template.itemTableName === 'string' &&
      template.itemTableName.trim() &&
      typeof template.linkedItemsFieldName === 'string' &&
      template.linkedItemsFieldName.trim(),
  )
}

function createFallbackWorkspace(): TemplateWorkspace {
  return {
    activeTemplateId: DEFAULT_TEST_TEMPLATE.id,
    customTemplates: [],
  }
}

function findTemplate(templateId: string, customTemplates: PrintTemplate[]): PrintTemplate | undefined {
  return mergeTemplates(customTemplates).find((template) => template.id === templateId)
}

function isCustomTemplate(value: unknown): value is PrintTemplate {
  if (!value || typeof value !== 'object') {
    return false
  }

  const template = value as PrintTemplate
  return (
    typeof template.id === 'string' &&
    typeof template.name === 'string' &&
    typeof template.documentKind === 'string' &&
    template.isBuiltIn === false
  )
}

function makeTemplateId(prefix: string): string {
  const random =
    typeof crypto !== 'undefined' && 'randomUUID' in crypto
      ? crypto.randomUUID()
      : `${Date.now()}-${Math.random().toString(16).slice(2)}`

  return `${prefix}-${random}`
}

function makeUniqueTemplateId(prefix: string, usedIds: Set<string>): string {
  const baseId = makeTemplateId(`uploaded-${prefix}`)
  let nextId = baseId
  let suffix = 2

  while (usedIds.has(nextId)) {
    nextId = `${baseId}-${suffix}`
    suffix += 1
  }

  return nextId
}

function makeUniqueTemplateName(name: string, usedNames: Set<string>): string {
  const baseName = name.trim() || '未命名单据模板'
  let nextName = baseName
  let suffix = 2

  while (usedNames.has(normalizeTemplateName(nextName))) {
    nextName = `${baseName}（${suffix}）`
    suffix += 1
  }

  return nextName
}

function normalizeTemplateName(name: string): string {
  return name.trim().normalize('NFKC').toLocaleLowerCase('zh-CN')
}

function cloneOfficialTemplate(template: PrintTemplate['officialTemplate']) {
  if (!template) {
    return undefined
  }

  const cloned = structuredClone(template)
  clearOfficialStaticImageSources(cloned.content)
  return cloned
}

function clearOfficialStaticImageSources(content: Record<string, unknown>): boolean {
  let removedSource = false
  const document = content.document as
    | {
        pages?: Array<{
          rows?: Array<{
            columns?: Array<{
              blocks?: Array<{
                type?: number
                imageConfig?: { file?: { url?: string } }
              }>
            }>
          }>
        }>
      }
    | undefined

  document?.pages?.forEach((page) => {
    page.rows?.forEach((row) => {
      row.columns?.forEach((column) => {
        column.blocks?.forEach((block) => {
          if (
            (!block.imageConfig && block.type !== 9) ||
            !block.imageConfig?.file?.url ||
            isOriginalTemplateImageUrl(block.imageConfig.file.url)
          ) {
            return
          }
          block.imageConfig.file.url = ''
          removedSource = true
        })
      })
    })
  })

  return removedSource
}

function cloneDesignOverrides(overrides: PrintTemplate['designOverrides']) {
  if (!overrides) {
    return undefined
  }

  return structuredClone(overrides)
}

function parseDeletedTemplates(value: unknown): Record<string, number> | undefined {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return undefined
  const result: Record<string, number> = {}
  for (const [id, deletedAt] of Object.entries(value as Record<string, unknown>)) {
    if (typeof deletedAt === 'number' && Number.isFinite(deletedAt)) result[id] = deletedAt
  }
  return Object.keys(result).length ? result : undefined
}

function combineDeletedTemplates(
  a: Record<string, number> | undefined,
  b: Record<string, number> | undefined,
): Record<string, number> | undefined {
  if (!a && !b) return undefined
  const result: Record<string, number> = { ...(b ?? {}) }
  for (const [id, deletedAt] of Object.entries(a ?? {})) {
    result[id] = Math.max(result[id] ?? 0, deletedAt)
  }
  return result
}

/** 模板在删除之后没有再被修改过，就算已删除（删除后又重新编辑/恢复的模板保留）。 */
function isDeletedAfterEdit(template: PrintTemplate, deletedTemplates: Record<string, number>): boolean {
  const deletedAt = deletedTemplates[template.id]
  if (deletedAt === undefined) return false
  const updatedAt = Date.parse(template.updatedAt)
  return !Number.isFinite(updatedAt) || updatedAt <= deletedAt
}

/** 从备份恢复或重新导入时，去掉这些模板的删除记录，让它们正常回来。 */
export function clearDeletedTemplates(workspace: TemplateWorkspace, templateIds: string[]): TemplateWorkspace {
  if (!workspace.deletedTemplates) return workspace
  const next = { ...workspace.deletedTemplates }
  templateIds.forEach((id) => delete next[id])
  return { ...workspace, deletedTemplates: Object.keys(next).length ? next : undefined }
}
