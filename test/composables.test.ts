import { describe, expect, it, vi } from 'vitest'
import { nextTick } from 'vue'

import { useExcelWorkbook } from '../src/runtime/composables/useExcelWorkbook'
import type { WorkbookSnapshot } from '../src/runtime/types'

function memoryStorage() {
  const data = new Map<string, string>()
  return {
    data,
    getItem: (key: string) => data.get(key) ?? null,
    setItem: vi.fn((key: string, value: string) => void data.set(key, value)),
    removeItem: (key: string) => void data.delete(key),
  }
}

const snapshot = (name: string) => ({ version: 1, workbook: { name } }) as unknown as WorkbookSnapshot

describe('useExcelWorkbook', () => {
  it('saves edits, restores without marking dirty, and clears', async () => {
    vi.useFakeTimers()
    const storage = memoryStorage()
    const book = useExcelWorkbook('budget', {
      storage,
      autosave: 100,
      initial: snapshot('initial'),
      restoreOnMount: false,
    })
    expect(book.dirty.value).toBe(false)

    book.snapshot.value = snapshot('edited')
    await nextTick()
    expect(book.dirty.value).toBe(true)
    vi.advanceTimersByTime(100)
    await Promise.resolve()
    expect(storage.data.get('nee:budget')).toContain('edited')
    expect(book.dirty.value).toBe(false)

    storage.data.set('nee:budget', JSON.stringify(snapshot('stored')))
    storage.setItem.mockClear()
    expect(await book.restore()).toBe(true)
    await nextTick()
    vi.advanceTimersByTime(500)
    expect(book.snapshot.value?.workbook.name).toBe('stored')
    expect(book.dirty.value).toBe(false)
    expect(storage.setItem).not.toHaveBeenCalled()

    await book.clear()
    await nextTick()
    expect(storage.data.has('nee:budget')).toBe(false)
    expect(book.snapshot.value?.workbook.name).toBe('initial')
    expect(book.dirty.value).toBe(false)
    vi.useRealTimers()
  })
})
