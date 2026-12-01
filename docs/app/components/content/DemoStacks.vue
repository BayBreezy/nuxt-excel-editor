<script setup lang="ts">
const tab = ref('nuxt-ui')
const workbook = shallowRef(budgetWorkbook())

// Stand-ins for each design system's tokens, scoped to the demo.
const stacks = {
  'nuxt-ui': {
    label: 'Nuxt UI',
    theme: 'nuxt-ui',
    tokens: {
      '--ui-bg': '#ffffff',
      '--ui-bg-muted': '#f8fafc',
      '--ui-bg-elevated': '#f1f5f9',
      '--ui-text': '#334155',
      '--ui-text-muted': '#64748b',
      '--ui-border': '#e2e8f0',
      '--ui-border-accented': '#cbd5e1',
      '--ui-primary': '#00a155',
      '--ui-error': '#ef4444',
      '--ui-radius': '0.25rem',
      '--ui-text-inverted': '#ffffff',
    },
  },
  tailwind: {
    label: 'Tailwind',
    theme: 'tailwind',
    tokens: {
      '--color-white': '#ffffff',
      '--color-gray-50': '#f9fafb',
      '--color-gray-100': '#f3f4f6',
      '--color-gray-200': '#e5e7eb',
      '--color-gray-900': '#111827',
      '--color-gray-500': '#6b7280',
      '--color-primary-600': '#e11d48',
      '--radius-lg': '0.75rem',
    },
  },
  plain: {
    label: 'Plain CSS',
    theme: 'none',
    tokens: {
      '--nee-surface': '#fdfbf7',
      '--nee-text': '#3b2f2f',
      '--nee-border': '#e0d6c8',
      '--nee-accent': '#b45309',
      '--nee-header-surface': '#f5efe6',
      '--nee-radius': '2px',
      '--nee-font-family': 'ui-serif, Georgia, serif',
    },
  },
} as const
</script>

<template>
  <UiTabs v-model="tab" class="w-full">
    <UiTabsList class="w-fit">
      <UiTabsTrigger v-for="(stack, key) in stacks" :key="key" :value="key">{{ stack.label }}</UiTabsTrigger>
    </UiTabsList>
    <div v-for="(stack, key) in stacks" v-show="tab === key" :key="key" class="flex flex-col gap-3">
      <div v-if="tab === key" :style="stack.tokens" class="rounded-xl bg-[var(--ui-bg,transparent)] p-0">
        <NuxtExcelEditor
          v-model="workbook"
          :theme="stack.theme"
          appearance="light"
          :height="320"
          :aria-label="`${stack.label} workbook`"
        />
      </div>
      <p class="text-xs text-muted-foreground">
        <code>theme="{{ stack.theme }}"</code> reading
        <code>{{ Object.keys(stack.tokens).slice(0, 4).join(', ') }}…</code>
      </p>
    </div>
  </UiTabs>
</template>
