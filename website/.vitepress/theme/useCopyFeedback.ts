import { onUnmounted, shallowRef } from 'vue'
import { copyToClipboard } from './clipboard'

export function useCopyFeedback<T>() {
  const copied = shallowRef<T | null>(null)
  let timer: ReturnType<typeof setTimeout> | undefined
  let active = true
  let request = 0

  async function copy(text: string, indicator: T) {
    const current = ++request
    if (!await copyToClipboard(text) || !active || current !== request) return
    copied.value = indicator
    if (timer) clearTimeout(timer)
    timer = setTimeout(() => { copied.value = null }, 2000)
  }

  onUnmounted(() => {
    active = false
    if (timer) clearTimeout(timer)
  })

  return { copied, copy }
}
