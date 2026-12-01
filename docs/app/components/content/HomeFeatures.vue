<script setup lang="ts">
const features = [
  {
    icon: 'lucide:sigma',
    title: 'Live formulas',
    text: 'Cross-sheet references, dynamic arrays, XLOOKUP, SUMIFS and hundreds more, recalculated in the browser.',
  },
  {
    icon: 'lucide:file-spreadsheet',
    title: 'XLSX and CSV',
    text: 'Open, drop and download files. Styles, merges, links, notes, validation, filters and conditional formats survive the round trip.',
  },
  {
    icon: 'lucide:rows-3',
    title: 'Records mode',
    text: 'Bind an array of objects with typed columns, dropdowns, read-only fields and validation, like a data grid that speaks Excel.',
  },
  {
    icon: 'lucide:palette',
    title: 'Matches your theme',
    text: 'Reads UI Thing, shadcn, Nuxt UI or Tailwind tokens and follows dark mode and theme switches live. Every value is a CSS variable.',
  },
  {
    icon: 'lucide:puzzle',
    title: 'Opt-in features',
    text: 'Hyperlinks, notes, images, tables, comments and crosshair highlighting. Only the features you enable are bundled.',
  },
  {
    icon: 'lucide:hard-drive',
    title: 'Local-first',
    text: 'Everything runs in the browser. Persist the JSON snapshot wherever you like with useExcelWorkbook().',
  },
]
const stacks = [
  { icon: 'simple-icons:tailwindcss', label: 'Tailwind CSS' },
  { icon: 'simple-icons:nuxt', label: 'Nuxt UI' },
  { icon: 'lucide:component', label: 'UI Thing / shadcn-vue' },
  { icon: 'simple-icons:css', label: 'Plain CSS' },
]
</script>

<template>
  <div class="not-prose">
    <UiContainer class="py-16">
      <div class="mx-auto max-w-2xl text-center">
        <h2 class="text-3xl font-bold tracking-tight text-balance">
          Everything a spreadsheet needs, nothing your app doesn't
        </h2>
        <p class="mt-3 text-muted-foreground">
          One component, powered by the open-source Univer engine and Hucre for files.
        </p>
      </div>
      <div class="mt-10 grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
        <UiCard v-for="feature in features" :key="feature.title" class="gap-3 p-6">
          <Icon :name="feature.icon" class="size-6 text-primary" />
          <h3 class="font-semibold">{{ feature.title }}</h3>
          <p class="text-sm text-muted-foreground">{{ feature.text }}</p>
        </UiCard>
      </div>
    </UiContainer>
    <UiContainer class="pb-16">
      <div class="rounded-2xl border bg-muted/40 p-8 text-center">
        <p class="text-sm font-medium tracking-wide text-muted-foreground uppercase">Drops into your stack</p>
        <div class="mt-5 flex flex-wrap justify-center gap-3">
          <UiBadge v-for="stack in stacks" :key="stack.label" variant="outline" class="gap-2 px-3 py-1.5 text-sm">
            <Icon :name="stack.icon" class="size-4" /> {{ stack.label }}
          </UiBadge>
        </div>
        <div class="mt-6 flex justify-center gap-3">
          <UiButton to="/docs/theming/overview">How theming works</UiButton>
          <UiButton variant="outline" to="/docs/examples/theme-playground">Theme playground</UiButton>
        </div>
      </div>
    </UiContainer>
  </div>
</template>
