<script setup lang="ts">
definePageMeta({ layout: false })
useSeoMeta({ robots: 'noindex' })
useParentThemeSync()
// Only this chromeless iframe page locks scrolling. A global style block would
// leak to every page once this chunk loads.
useHead({ htmlAttrs: { style: 'overflow: hidden' }, bodyAttrs: { style: 'overflow: hidden' } })

const workbook = shallowRef(showcaseWorkbook())
</script>

<template>
  <main class="h-dvh bg-background p-0">
    <NuxtExcelEditor
      v-model="workbook"
      class="hero-editor h-full rounded-none border-0"
      aria-label="Launch plan workbook"
      :file-bar="false"
    />
  </main>
</template>
