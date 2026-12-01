<script setup lang="ts">
const report = shallowRef(showcaseWorkbook())
</script>

<template>
  <NuxtExcelEditor
    v-model="report"
    readonly
    :toolbar="false"
    :formula-bar="false"
    :sheet-tabs="false"
    :context-menu="false"
    :height="340"
    filename="launch-plan"
    aria-label="Launch plan report"
  >
    <template #file-bar="{ ready, busy, download }">
      <UiBadge variant="outline" class="gap-1.5"><Icon name="lucide:lock" class="size-3.5" /> Read-only</UiBadge>
      <span class="flex-1" />
      <UiButton size="sm" variant="outline" :disabled="!ready || busy" @click="download('xlsx')">
        <Icon name="lucide:download" class="size-4" /> Download XLSX
      </UiButton>
    </template>
  </NuxtExcelEditor>
</template>
