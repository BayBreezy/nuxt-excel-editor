<script setup lang="ts">
import type { WorkbookFileFormat } from '../../../../src/runtime/types'

defineProps<{
  ready: boolean
  busy: boolean
  readonly: boolean
  filename?: string
  open: () => void
  download: (format: WorkbookFileFormat) => Promise<void>
  undo?: () => Promise<boolean>
  redo?: () => Promise<boolean>
}>()
</script>

<template>
  <UiButton v-if="!readonly" size="sm" :disabled="!ready || busy" @click="open">
    <Icon name="lucide:folder-open" class="size-4" /> Open file
  </UiButton>
  <UiButton size="sm" variant="outline" :disabled="!ready || busy" @click="download('xlsx')">
    <Icon name="lucide:file-spreadsheet" class="size-4" /> Download XLSX
  </UiButton>
  <UiButton size="sm" variant="outline" :disabled="!ready || busy" @click="download('csv')">
    <Icon name="lucide:file-text" class="size-4" /> Download CSV
  </UiButton>
  <template v-if="undo && redo && !readonly">
    <span class="flex-1" />
    <UiButton size="icon-sm" variant="ghost" aria-label="Undo" :disabled="!ready || busy" @click="undo()">
      <Icon name="lucide:undo-2" class="size-4" />
    </UiButton>
    <UiButton size="icon-sm" variant="ghost" aria-label="Redo" :disabled="!ready || busy" @click="redo()">
      <Icon name="lucide:redo-2" class="size-4" />
    </UiButton>
  </template>
</template>
