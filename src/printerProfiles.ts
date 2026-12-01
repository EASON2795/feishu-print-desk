// 打印人员：每位同事的表头联系方式（电话、邮箱）。
// 默认按记录的“负责人”自动选择，也可以在插件里手动指定。
// 资料保存在飞书 Base 的插件存储里（同一个 Base 的同事共用），本机 localStorage 作为备份。
import { bitable } from '@lark-base-open/js-sdk'
import type { PrinterProfile, PrinterSettings } from './types'

const STORAGE_KEY = 'pi-printer-settings-v1'
const HOST_TIMEOUT_MS = 4000

// 公开代码里不预填任何人的电话、邮箱：打印人员资料在插件里“管理打印人员”填写，保存在飞书里。
export const DEFAULT_PRINTER_SETTINGS: PrinterSettings = {
  selectedId: '',
  profiles: [],
}

export function normalizePrinterSettings(value: unknown): PrinterSettings | null {
  if (!value || typeof value !== 'object') return null
  const raw = value as Partial<PrinterSettings>
  if (!Array.isArray(raw.profiles)) return null
  const profiles = raw.profiles
    .filter((profile): profile is PrinterProfile => Boolean(profile) && typeof profile === 'object')
    .map((profile, index) => ({
      id: String(profile.id || `p${Date.now()}-${index}`),
      name: String(profile.name ?? ''),
      ownerNames: String(profile.ownerNames ?? ''),
      phone: String(profile.phone ?? ''),
      email: String(profile.email ?? ''),
    }))
  const selectedId = profiles.some((profile) => profile.id === raw.selectedId) ? String(raw.selectedId) : ''
  return { profiles, selectedId }
}

function withTimeout<T>(promise: Promise<T>): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = window.setTimeout(() => reject(new Error('timeout')), HOST_TIMEOUT_MS)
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

function readLocal(): PrinterSettings | null {
  try {
    const text = window.localStorage.getItem(STORAGE_KEY)
    return text ? normalizePrinterSettings(JSON.parse(text)) : null
  } catch {
    return null
  }
}

export function loadLocalPrinterSettings(): PrinterSettings {
  return readLocal() ?? DEFAULT_PRINTER_SETTINGS
}

export async function loadPrinterSettings(): Promise<PrinterSettings> {
  try {
    const hostValue = await withTimeout(bitable.bridge.getData<unknown>(STORAGE_KEY))
    const normalized = normalizePrinterSettings(hostValue)
    if (normalized) return normalized
  } catch {
    // 不在飞书里或飞书存储不可用时，读本机备份。
  }
  return readLocal() ?? DEFAULT_PRINTER_SETTINGS
}

export async function savePrinterSettings(settings: PrinterSettings): Promise<void> {
  try {
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(settings))
  } catch {
    // ignore
  }
  try {
    await withTimeout(bitable.bridge.setData(STORAGE_KEY, settings))
  } catch {
    // 飞书存储不可用时，只保留本机备份。
  }
}

function splitNames(value: string): string[] {
  return value
    .split(/[,，、;；/\s]+/)
    .map((name) => name.trim().toLowerCase())
    .filter(Boolean)
}

export function findProfileByOwner(profiles: PrinterProfile[], ownerName: string | undefined): PrinterProfile | null {
  const owners = splitNames(ownerName ?? '')
  if (!owners.length) return null
  return (
    profiles.find((profile) => {
      const names = [...splitNames(profile.ownerNames), ...splitNames(profile.name)]
      return names.some((name) => owners.includes(name))
    }) ?? null
  )
}

/** 手动指定优先；否则按负责人匹配；都没有时返回 null（模板保持原样）。 */
export function resolvePrinterProfile(
  settings: PrinterSettings | undefined,
  ownerName: string | undefined,
): PrinterProfile | null {
  if (!settings) return null
  if (settings.selectedId) {
    const manual = settings.profiles.find((profile) => profile.id === settings.selectedId)
    if (manual) return manual
  }
  return findProfileByOwner(settings.profiles, ownerName)
}

function phoneDigits(phone: string): string {
  const digits = phone.replace(/\D/g, '')
  // 中国手机号取后 11 位，避免 +86 / 86 前缀写法不同导致匹配不到。
  return digits.length > 11 ? digits.slice(-11) : digits
}

/** 电话能不能用来替换表头：要能认出一个完整的 11 位手机号。空着也算没问题。 */
export function isPhoneUsable(phone: string): boolean {
  if (!phone.trim()) return true
  return /^1[3-9]\d{9}$/.test(phoneDigits(phone))
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

/**
 * 把模板里的固定文字换成当前打印人员的信息：
 * 1. {{打印人员}} / {{打印人员电话}} / {{打印人员邮箱}} 占位符；
 * 2. 旧模板里写死的其他同事电话、邮箱，自动换成当前打印人员的。
 */
export function applyPrinterProfileToText(
  text: string,
  profile: PrinterProfile | null,
  allProfiles: PrinterProfile[],
): string {
  if (!profile || !text) return text
  let result = text
    .replace(/\{\{\s*打印人员电话\s*\}\}/g, profile.phone)
    .replace(/\{\{\s*打印人员邮箱\s*\}\}/g, profile.email)
    .replace(/\{\{\s*打印人员\s*\}\}/g, profile.name)

  const targetDigits = phoneDigits(profile.phone)
  for (const other of allProfiles) {
    if (other.id === profile.id) continue
    const otherDigits = phoneDigits(other.phone)
    if (otherDigits.length >= 7 && targetDigits && otherDigits !== targetDigits) {
      result = result.replace(new RegExp(`(?<!\\d)${escapeRegExp(otherDigits)}(?!\\d)`, 'g'), targetDigits)
    }
    const otherEmail = other.email.trim()
    if (otherEmail && profile.email.trim() && otherEmail.toLowerCase() !== profile.email.trim().toLowerCase()) {
      result = result.replace(new RegExp(escapeRegExp(otherEmail), 'gi'), profile.email.trim())
    }
  }

  // 表头联系方式行（同一行里既有邮箱又有手机号，如 “Tel: +86-135… Email: sale01@…”）：
  // 不管原来写的是谁，都换成当前打印人员的，不需要先把原来那个人也录成打印人员。
  // 只有电话、没有邮箱的行（如公司地址电话、委托代理人电话）不动。
  const email = profile.email.trim()
  if (EMAIL_RE.test(result)) {
    if (email) result = result.replace(EMAIL_RE_GLOBAL, email)
    if (targetDigits.length === 11) {
      result = result.replace(MOBILE_RE_GLOBAL, targetDigits)
    }
  }
  return result
}

const EMAIL_RE = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/
const EMAIL_RE_GLOBAL = new RegExp(EMAIL_RE.source, 'g')
const MOBILE_RE_GLOBAL = /(?<!\d)1[3-9]\d{9}(?!\d)/g

export function getPrinterFieldValue(leafName: string, profile: PrinterProfile | null): string | null {
  if (!profile) return null
  if (leafName === '打印人员' || leafName === '打印人员姓名') return profile.name
  if (leafName === '打印人员电话') return profile.phone
  if (leafName === '打印人员邮箱') return profile.email
  return null
}
