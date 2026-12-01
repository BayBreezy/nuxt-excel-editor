<script setup lang="ts">
// Markdown can only render global components. Forward to Docd's landing hero.
defineOptions({ inheritAttrs: false })
</script>

<template>
  <LandingHero v-bind="$attrs">
    <template v-for="(_, name) in $slots" #[name]="scope">
      <slot :name="name" v-bind="scope ?? {}" />
    </template>
  </LandingHero>
</template>
