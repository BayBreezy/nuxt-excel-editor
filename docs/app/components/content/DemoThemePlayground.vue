<script setup lang="ts">
import type { EditorAppearance, EditorTheme } from '../../../../src/runtime/types'

const workbook = shallowRef(showcaseWorkbook())
const theme = ref<EditorTheme>('auto')
const appearance = ref<EditorAppearance>('auto')
const radius = ref<number | undefined>()
const fontFamily = ref('')
const overrides = reactive({
  accent: { on: false, value: '#7c3aed' },
  surface: { on: false, value: '#fffdf7' },
  text: { on: false, value: '#1f2937' },
  border: { on: false, value: '#d6d3d1' },
  'header-surface': { on: false, value: '#f5f5f4' },
  'grid-line': { on: false, value: '#e7e5e4' },
})

const style = computed(() => {
  const result: Record<string, string> = {}
  for (const [name, token] of Object.entries(overrides)) {
    if (token.on) result[`--nee-${name}`] = token.value
  }
  if (radius.value !== undefined) result['--nee-radius'] = `${radius.value}px`
  if (fontFamily.value) result['--nee-font-family'] = fontFamily.value
  return result
})

const css = computed(() => {
  const lines = Object.entries(style.value).map(([name, value]) => `  ${name}: ${value};`)
  return `.my-editor {\n${lines.length ? lines.join('\n') : '  /* using the preset */'}\n}`
})

function reset() {
  for (const token of Object.values(overrides)) token.on = false
  radius.value = undefined
  fontFamily.value = ''
}

const select = 'h-8 rounded-md border border-input bg-background px-2 text-sm'
</script>

<template>
  <div class="flex flex-col gap-4">
    <div class="grid grid-cols-[repeat(auto-fill,minmax(15rem,1fr))] gap-3 rounded-lg border bg-card p-4 text-sm">
      <label class="flex flex-col gap-1">
        <span class="font-medium">theme</span>
        <select v-model="theme" :class="select" aria-label="Theme preset">
          <option value="auto">auto</option>
          <option value="ui-thing">ui-thing</option>
          <option value="nuxt-ui">nuxt-ui</option>
          <option value="tailwind">tailwind</option>
          <option value="none">none</option>
        </select>
      </label>
      <label class="flex flex-col gap-1">
        <span class="font-medium">appearance</span>
        <select v-model="appearance" :class="select" aria-label="Appearance">
          <option value="auto">auto</option>
          <option value="light">light</option>
          <option value="dark">dark</option>
        </select>
      </label>
      <label class="flex flex-col gap-1">
        <span class="font-medium"
          >--nee-radius
          <span class="text-muted-foreground">{{ radius === undefined ? 'preset' : `${radius}px` }}</span></span
        >
        <input v-model.number="radius" type="range" min="0" max="24" class="accent-primary" aria-label="Radius" />
      </label>
      <label class="flex flex-col gap-1">
        <span class="font-medium">--nee-font-family</span>
        <select v-model="fontFamily" :class="select" aria-label="Font family">
          <option value="">preset</option>
          <option value="ui-sans-serif, system-ui">System sans</option>
          <option value="ui-serif, Georgia, serif">Serif</option>
          <option value="ui-monospace, monospace">Monospace</option>
        </select>
      </label>
      <label v-for="(token, name) in overrides" :key="name" class="flex min-w-0 items-center gap-2">
        <input
          v-model="token.on"
          type="checkbox"
          class="shrink-0 rounded border-input"
          :aria-label="`Override --nee-${name}`"
        />
        <input
          v-model="token.value"
          type="color"
          class="h-7 w-9 shrink-0 cursor-pointer rounded border bg-transparent p-0.5"
          :disabled="!token.on"
          :aria-label="`--nee-${name} color`"
        />
        <code class="min-w-0 truncate text-xs" :title="`--nee-${name}`">--nee-{{ name }}</code>
      </label>
      <div class="col-span-full flex flex-wrap items-center gap-2">
        <UiButton size="sm" variant="outline" @click="reset">Reset overrides</UiButton>
        <p class="text-xs text-muted-foreground">
          Tip: change the docs theme or dark mode in the sidebar. The editor follows it live.
        </p>
      </div>
    </div>
    <NuxtExcelEditor
      v-model="workbook"
      :theme="theme"
      :appearance="appearance"
      :style="style"
      :height="380"
      :file-bar="false"
      class="playground-editor"
      aria-label="Theme playground workbook"
    />
    <pre
      class="overflow-auto rounded-lg border bg-muted p-3 text-xs"
      aria-label="Generated CSS"
    ><code>{{ css }}</code></pre>
  </div>
</template>
