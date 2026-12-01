<script setup lang="ts">
useSeoMeta({ title: 'Playground', description: 'Try the Nuxt Excel Editor: formulas, files, snapshots and theming.' })

const { snapshot, dirty, savedAt, save, restore } = useExcelWorkbook('demo', {
  initial: budgetWorkbook(),
  autosave: false,
  restoreOnMount: false,
})
const status = ref('')
const showSecond = ref(false)
const readOnly = ref(false)
const colorMode = useColorMode()
const dark = computed({
  get: () => colorMode.value === 'dark',
  set: (value) => {
    colorMode.preference = value ? 'dark' : 'light'
  },
})

async function saveSnapshot() {
  await save()
  status.value = 'Workbook saved'
}

async function restoreSnapshot() {
  status.value = (await restore()) ? 'Workbook restored' : 'Nothing saved yet'
}
</script>

<template>
  <main class="mx-auto flex max-w-7xl flex-col gap-5 px-4 py-8">
    <div class="flex flex-wrap items-end justify-between gap-4">
      <div>
        <UiBadge variant="outline" class="mb-2">Playground</UiBadge>
        <h1 class="text-3xl font-semibold tracking-tight">Project budget</h1>
        <p class="mt-1 text-muted-foreground">
          Edit the hours or the rate on the second sheet; the cost recalculates. Open or drop an XLSX or CSV file.
        </p>
      </div>
      <UiButton variant="link" to="/docs/getting-started/installation">Read the docs</UiButton>
    </div>

    <div class="flex flex-wrap items-center gap-x-5 gap-y-3 rounded-lg border bg-card p-3 text-sm">
      <UiButton size="sm" variant="outline" @click="saveSnapshot">
        <Icon name="lucide:save" class="size-4" /> Save snapshot
      </UiButton>
      <UiButton size="sm" variant="outline" @click="restoreSnapshot">
        <Icon name="lucide:history" class="size-4" /> Restore snapshot
      </UiButton>
      <label class="flex items-center gap-2"
        ><input v-model="dark" type="checkbox" class="rounded border-input" /> Dark theme</label
      >
      <label class="flex items-center gap-2"
        ><input v-model="readOnly" type="checkbox" class="rounded border-input" /> Read-only</label
      >
      <label class="flex items-center gap-2"
        ><input v-model="showSecond" type="checkbox" class="rounded border-input" /> Second editor</label
      >
      <span class="ml-auto text-muted-foreground" role="status">
        {{ status || (dirty ? 'Unsaved changes' : savedAt ? `Saved ${savedAt.toLocaleTimeString()}` : '') }}
      </span>
    </div>

    <NuxtExcelEditor
      v-model="snapshot"
      class="budget-editor"
      theme="ui-thing"
      :appearance="dark ? 'dark' : 'light'"
      :readonly="readOnly"
      filename="project-budget"
    >
      <template #file-bar="bar">
        <DemoFileBar v-bind="bar" />
      </template>
    </NuxtExcelEditor>

    <section v-if="showSecond" class="flex flex-col gap-2">
      <h2 class="text-lg font-semibold">A second, independent editor</h2>
      <p class="text-sm text-muted-foreground">
        <code>theme="none"</code> with <code>appearance="dark"</code> uses the built-in dark palette, whatever the page
        theme.
      </p>
      <NuxtExcelEditor theme="none" appearance="dark" class="secondary-editor" aria-label="Second workbook" />
    </section>
  </main>
</template>

<style scoped>
.budget-editor {
  --nee-height: 30rem;
  --nee-accent: #276d63;
}
.budget-editor[data-nee-appearance='dark'] {
  --nee-accent: #65c9af;
}
.secondary-editor {
  --nee-accent: #d588f5;
  --nee-height: 21rem;
}
</style>
