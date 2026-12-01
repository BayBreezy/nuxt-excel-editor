<script setup lang="ts">
import type { WorkbookFileNotice } from '../../../../src/runtime/types'

const workbook = shallowRef(budgetWorkbook())
const notices = ref<WorkbookFileNotice[]>([])
</script>

<template>
  <NuxtExcelEditor
    v-model="workbook"
    :height="380"
    filename="project-budget"
    aria-label="File exchange workbook"
    @file-notices="notices = $event"
  >
    <template #file-bar="bar">
      <DemoFileBar v-bind="bar" />
      <span class="ml-auto hidden text-xs text-muted-foreground sm:inline">or drop an .xlsx / .csv file here</span>
    </template>
    <template #feedback="{ error }">
      <div
        v-if="error || notices.length"
        class="mx-3 my-2 rounded-md border px-3 py-2 text-sm"
        :class="error ? 'border-destructive/50 text-destructive' : 'bg-muted/50'"
      >
        <p v-if="error" role="alert">{{ error }}</p>
        <template v-else>
          <p class="font-medium">Compatibility notes</p>
          <ul class="list-disc pl-5 text-muted-foreground">
            <li v-for="notice in notices" :key="`${notice.sheet}-${notice.feature}`">
              {{ notice.sheet ? `${notice.sheet}: ` : '' }}{{ notice.feature }}
            </li>
          </ul>
        </template>
      </div>
    </template>
    <template #dropzone>
      <span class="flex items-center gap-2"><Icon name="lucide:file-down" class="size-5" /> Drop to open</span>
    </template>
  </NuxtExcelEditor>
</template>
