import { describe, expect, it } from 'vitest'

import { fromXlsxStyle } from '../src/runtime/xlsx-styles'

const palette = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47']

describe('fromXlsxStyle font colors', () => {
  it("leaves Excel's automatic text color unset so it follows the editor theme", () => {
    expect(fromXlsxStyle({ font: { color: { theme: 1 } } }, palette)?.cl).toBeUndefined()
    expect(fromXlsxStyle({ font: { color: { indexed: 64 } } }, palette)?.cl).toBeUndefined()
  })

  it('keeps colors the author chose, including explicit black', () => {
    expect(fromXlsxStyle({ font: { color: { rgb: 'FF000000' } } }, palette)?.cl).toEqual({ rgb: '#000000' })
    expect(fromXlsxStyle({ font: { color: { theme: 4 } } }, palette)?.cl).toEqual({ rgb: '#4472C4' })
    expect(fromXlsxStyle({ font: { color: { theme: 1, tint: 0.5 } } }, palette)?.cl).toBeDefined()
  })
})
