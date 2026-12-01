/**
 * Embedded demo pages run in an iframe. Follow theme, radius and color-mode
 * changes that the docs page makes in localStorage.
 */
export function useParentThemeSync() {
  const colorMode = useColorMode()
  function onStorage(event: StorageEvent) {
    const root = document.documentElement
    if (event.key === 'docs-color-theme' && event.newValue) {
      for (const name of [...root.classList]) {
        if (name.startsWith('theme-')) root.classList.remove(name)
      }
      root.classList.add(event.newValue)
    } else if (event.key === 'docs-radius' && event.newValue) {
      root.style.setProperty('--radius', event.newValue)
    } else if (event.key === 'nuxt-color-mode' && event.newValue) {
      colorMode.preference = event.newValue
    }
  }
  onMounted(() => window.addEventListener('storage', onStorage))
  onBeforeUnmount(() => window.removeEventListener('storage', onStorage))
}
