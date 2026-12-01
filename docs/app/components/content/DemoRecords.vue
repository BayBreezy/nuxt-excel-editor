<script setup lang="ts">
import type { RecordChangeEvent, RecordValidationError } from '../../../../src/runtime/types'

const tasks = ref(sampleTasks())
const errors = ref<RecordValidationError[]>([])
const lastChange = ref('Edit a cell, add a row under the data, or delete a row.')

function describe(change: RecordChangeEvent<Task>) {
  const parts = [
    change.added.length && `${change.added.length} added`,
    change.updated.length && `${change.updated.length} updated`,
    change.removed.length && `${change.removed.length} removed`,
  ].filter(Boolean)
  lastChange.value = parts.join(', ') || 'No changes'
}

function addTask() {
  const id = Math.max(0, ...tasks.value.map((task) => task.id)) + 1
  tasks.value = [
    ...tasks.value,
    { id, title: 'New task', owner: '', status: 'todo', estimate: 1, due: '', billable: false },
  ]
}
</script>

<template>
  <div class="flex flex-col gap-4">
    <NuxtExcelEditor
      v-model:rows="tasks"
      :columns="taskColumns"
      row-key="id"
      sheet-name="Tasks"
      :sheet-tabs="false"
      :height="380"
      aria-label="Task records"
      @rows-change="describe"
      @validate="errors = $event"
    >
      <template #file-bar="bar">
        <DemoFileBar v-bind="bar" />
        <UiButton size="sm" variant="secondary" @click="addTask">
          <Icon name="lucide:plus" class="size-4" /> Add task
        </UiButton>
      </template>
      <template #feedback="{ error }">
        <p v-if="error" role="alert" class="mx-3 my-2 text-sm text-destructive">{{ error }}</p>
      </template>
    </NuxtExcelEditor>
    <div class="grid min-w-0 gap-3 text-sm md:grid-cols-[1fr_1fr_1.4fr]">
      <div class="rounded-lg border bg-card p-3">
        <p class="font-medium">Last change</p>
        <p class="text-muted-foreground" role="status">{{ lastChange }}</p>
      </div>
      <div class="rounded-lg border bg-card p-3">
        <p class="font-medium">Validation</p>
        <ul v-if="errors.length" class="mt-1 space-y-1 text-destructive">
          <li v-for="error in errors" :key="`${error.index}-${error.field}`">
            Row {{ error.index + 1 }}: {{ error.message }}
          </li>
        </ul>
        <p v-else class="text-muted-foreground">All rows are valid.</p>
      </div>
      <pre
        class="max-h-40 overflow-auto rounded-lg border bg-muted p-3 text-xs text-foreground"
        aria-label="Rows"
      ><code>{{ JSON.stringify(tasks, null, 2) }}</code></pre>
    </div>
  </div>
</template>
