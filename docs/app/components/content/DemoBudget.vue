<script setup lang="ts">
const workbook = shallowRef(budgetWorkbook())
</script>

<template>
  <NuxtExcelEditor v-model="workbook" :height="420" aria-label="Budget workbook">
    <template #file-bar="bar">
      <DemoFileBar v-bind="bar" />
    </template>
  </NuxtExcelEditor>
</template>
