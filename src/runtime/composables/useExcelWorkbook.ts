import { getCurrentScope, onScopeDispose, ref, shallowRef, watch, type Ref, type ShallowRef } from 'vue'

import type { WorkbookSnapshot } from '../types'

export interface ExcelStorage {
  getItem(key: string): string | null | Promise<string | null>
  setItem(key: string, value: string): void | Promise<void>
  removeItem(key: string): void | Promise<void>
}

export interface UseExcelWorkbookOptions {
  /** Where to persist the snapshot. @default 'local' */
  storage?: 'local' | 'session' | ExcelStorage
  /** Save automatically after edits, waiting this many milliseconds. `false` disables autosave. @default 500 */
  autosave?: number | false
  /** Workbook to start with when nothing is stored. */
  initial?: WorkbookSnapshot
  /** Restore the stored workbook when the composable is created in the browser. @default true */
  restoreOnMount?: boolean
}

export interface UseExcelWorkbookReturn {
  /** Bind with `v-model`. */
  snapshot: ShallowRef<WorkbookSnapshot | undefined>
  /** `true` after an edit that has not been saved. */
  dirty: Ref<boolean>
  /** When the snapshot was last saved. */
  savedAt: Ref<Date | undefined>
  save: () => Promise<void>
  /** Load the stored snapshot. Returns `false` when nothing is stored. */
  restore: () => Promise<boolean>
  /** Remove the stored snapshot and reset to `initial`. */
  clear: () => Promise<void>
}

function resolveStorage(storage: UseExcelWorkbookOptions['storage']): ExcelStorage | undefined {
  if (typeof storage === 'object') return storage
  if (typeof window === 'undefined') return
  return storage === 'session' ? window.sessionStorage : window.localStorage
}

/**
 * Keep a workbook snapshot in browser storage (or your own async storage).
 *
 * ```vue
 * const { snapshot, dirty, save } = useExcelWorkbook('budget')
 * <NuxtExcelEditor v-model="snapshot" />
 * ```
 */
export function useExcelWorkbook(key: string, options: UseExcelWorkbookOptions = {}): UseExcelWorkbookReturn {
  const storageKey = `nee:${key}`
  const snapshot = shallowRef<WorkbookSnapshot | undefined>(options.initial)
  const dirty = ref(false)
  const savedAt = ref<Date>()
  const autosave = options.autosave ?? 500
  let timer: ReturnType<typeof setTimeout> | undefined
  // The snapshot that was loaded rather than edited. Watchers run after the
  // assignment, so compare identity instead of using a flag.
  let loaded = options.initial

  async function save() {
    clearTimeout(timer)
    const storage = resolveStorage(options.storage)
    if (!storage || !snapshot.value) return
    await storage.setItem(storageKey, JSON.stringify(snapshot.value))
    dirty.value = false
    savedAt.value = new Date()
  }

  async function restore() {
    const storage = resolveStorage(options.storage)
    const stored = storage ? await storage.getItem(storageKey) : null
    if (!stored) return false
    loaded = JSON.parse(stored) as WorkbookSnapshot
    snapshot.value = loaded
    dirty.value = false
    return true
  }

  async function clear() {
    clearTimeout(timer)
    await resolveStorage(options.storage)?.removeItem(storageKey)
    loaded = options.initial
    snapshot.value = loaded
    dirty.value = false
    savedAt.value = undefined
  }

  watch(snapshot, (value) => {
    if (value === loaded) return
    dirty.value = true
    if (autosave === false) return
    clearTimeout(timer)
    timer = setTimeout(() => void save(), autosave)
  })

  if (getCurrentScope()) onScopeDispose(() => clearTimeout(timer))
  if (typeof window !== 'undefined' && options.restoreOnMount !== false) void restore()

  return { snapshot, dirty, savedAt, save, restore, clear }
}
