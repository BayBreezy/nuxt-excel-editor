<script setup lang="ts">
import type { IRange } from '@univerjs/core'

const workbook = shallowRef(budgetWorkbook())
const log = ref<{ id: number; name: string; detail: string }[]>([])
let id = 0

function a1(range: IRange) {
  const col = (index: number) => String.fromCharCode(65 + index)
  const start = `${col(range.startColumn)}${range.startRow + 1}`
  const end = `${col(range.endColumn)}${range.endRow + 1}`
  return start === end ? start : `${start}:${end}`
}

function record(name: string, detail: string) {
  log.value = [{ id: ++id, name, detail }, ...log.value].slice(0, 12)
}
</script>

<template>
  <div class="flex flex-col gap-4">
    <NuxtExcelEditor
      v-model="workbook"
      :height="360"
      :file-bar="false"
      aria-label="Event demo workbook"
      @ready="record('ready', 'Univer API available')"
      @selection-change="record('selection-change', $event.ranges.map(a1).join(', '))"
      @cell-change="record('cell-change', $event.ranges.map(a1).join(', '))"
      @cell-click="record('cell-click', `row ${$event.row}, column ${$event.column}`)"
      @active-sheet-change="record('active-sheet-change', $event.name)"
      @update:model-value="record('update:modelValue', 'snapshot saved')"
    />
    <ol
      class="grid max-h-40 gap-1 overflow-auto rounded-lg border bg-card p-3 text-xs sm:grid-cols-2"
      aria-label="Event log"
    >
      <li v-if="!log.length" class="text-muted-foreground">Click and edit cells to see events.</li>
      <li v-for="entry in log" :key="entry.id" class="flex flex-col">
        <code class="font-semibold text-primary">{{ entry.name }}</code>
        <span class="truncate text-muted-foreground">{{ entry.detail }}</span>
      </li>
    </ol>
  </div>
</template>
