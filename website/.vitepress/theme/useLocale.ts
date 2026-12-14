import { computed } from 'vue'
import { useData } from 'vitepress'

export function useLocale() {
  const { lang } = useData()
  return computed(() => lang.value.startsWith('ko'))
}
