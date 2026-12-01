<script setup lang="ts">
import type { ExcelColumn } from '@baybreezy/nuxt-excel-editor'

interface Item extends Record<string, unknown> {
  id: number
  name: string
  qty: number
  done: boolean
}

const variant = useRuntimeConfig().public.variant
const { snapshot } = useExcelWorkbook('consumer', { autosave: 50 })
const editor = useExcelEditor('workbook')
const items = ref<Item[]>([
  { id: 1, name: 'Apples', qty: 3, done: false },
  { id: 2, name: 'Pears', qty: 5, done: true },
])
const columns: ExcelColumn<Item>[] = [
  { field: 'id', label: 'ID', type: 'number', readonly: true, width: 60 },
  { field: 'name', label: 'Name', width: 200 },
  { field: 'qty', label: 'Qty', type: 'number' },
  { field: 'done', label: 'Done', type: 'boolean' },
]
const sheets = ref(0)

function countSheets() {
  sheets.value = editor.value?.getSnapshot().workbook.sheetOrder.length ?? 0
}
</script>

<template>
  <main>
    <h1>Consumer app ({{ variant }})</h1>
    <NuxtExcelEditor
      ref="workbook"
      v-model="snapshot"
      aria-label="Workbook"
      :class="variant === 'nuxt-ui' ? 'h-[420px] rounded-none' : 'accented'"
    />
    <button type="button" @click="countSheets">Count sheets</button>
    <output data-testid="sheets">{{ sheets }}</output>
    <NuxtExcelEditor v-model:rows="items" :columns="columns" row-key="id" aria-label="Items" :file-bar="false" />
    <output data-testid="rows">{{ JSON.stringify(items) }}</output>
  </main>
</template>

<style>
.accented {
  --nee-accent: rgb(200, 30, 90);
}
</style>
