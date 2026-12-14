<script setup lang="ts">
import { ref, computed, watch } from 'vue'
import { withBase } from 'vitepress'
import { useLocale } from '../useLocale'
import { playbooks as tabs, playbookGuide, type AppId } from '../playbooks'
import { openLightbox } from '../lightbox'

const props = defineProps<{
  app?: AppId
}>()

const isKo = useLocale()

const activeId = ref<AppId>(props.app ?? 'excel')
const slideIndex = ref(0)

watch(
  () => props.app,
  (next) => {
    if (next) {
      activeId.value = next
      slideIndex.value = 0
    }
  }
)

const activeTab = computed(() => tabs.find((t) => t.id === (props.app ?? activeId.value)) ?? tabs[0])
const activeSlide = computed(() => activeTab.value.slides[slideIndex.value] ?? activeTab.value.slides[0])
const totalSlides = computed(() => activeTab.value.slides.length)

function selectTab(id: AppId) {
  if (activeId.value === id) return
  activeId.value = id
  slideIndex.value = 0
}

function prevSlide() {
  slideIndex.value = (slideIndex.value - 1 + totalSlides.value) % totalSlides.value
}

function nextSlide() {
  slideIndex.value = (slideIndex.value + 1) % totalSlides.value
}

function goToSlide(idx: number) {
  slideIndex.value = idx
}

function onStageKeydown(e: KeyboardEvent) {
  if (e.key === 'ArrowLeft') {
    e.preventDefault()
    prevSlide()
  } else if (e.key === 'ArrowRight') {
    e.preventDefault()
    nextSlide()
  }
}

function openSlideLightbox() {
  const slides = activeTab.value.slides.map((s) => {
    const caption = isKo.value ? s.captionKo : s.captionEn
    return {
      src: withBase(s.img),
      alt: caption,
      caption
    }
  })
  openLightbox(slides, slideIndex.value, (idx) => {
    slideIndex.value = idx
  })
}
</script>

<template>
  <div class="s2i-pb vp-raw" :class="[`is-${activeTab.id}`, { 'is-single': Boolean(props.app) }]">
    <div v-if="!props.app" class="s2i-pb-tabs" role="tablist" :aria-label="isKo ? 'Playbook 앱 선택' : 'Select Playbook app'">
      <button
        v-for="tab in tabs"
        :key="tab.id"
        type="button"
        role="tab"
        class="s2i-pb-tab"
        :class="[`tab-${tab.id}`, { active: activeId === tab.id }]"
        :aria-selected="activeId === tab.id"
        @click="selectTab(tab.id)"
      >
        <img :src="withBase(tab.icon)" alt="" width="20" height="20" aria-hidden="true" />
        <span class="s2i-pb-tab-title">{{ tab.shortName }}</span>
      </button>
    </div>

    <div
      class="s2i-pb-stage"
      :role="props.app ? 'region' : 'tabpanel'"
      tabindex="0"
      :aria-label="activeTab.name"
      @keydown="onStageKeydown"
    >
      <button
        type="button"
        class="s2i-pb-img-wrap"
        :title="isKo ? '클릭해서 크게 보기' : 'Click to enlarge'"
        @click="openSlideLightbox"
      >
        <img
          :key="activeSlide.img"
          :src="withBase(activeSlide.img)"
          :alt="isKo ? activeSlide.captionKo : activeSlide.captionEn"
          class="s2i-pb-img"
        />
      </button>

      <button
        type="button"
        class="s2i-pb-nav s2i-pb-prev"
        :aria-label="isKo ? '이전 미리보기' : 'Previous preview'"
        @click="prevSlide"
      >
        <svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="m15 18-6-6 6-6" />
        </svg>
      </button>

      <button
        type="button"
        class="s2i-pb-nav s2i-pb-next"
        :aria-label="isKo ? '다음 미리보기' : 'Next preview'"
        @click="nextSlide"
      >
        <svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="m9 18 6-6-6-6" />
        </svg>
      </button>
    </div>

    <div class="s2i-pb-footer">
      <div class="s2i-pb-info">
        <div class="s2i-pb-caption-row">
          <span class="s2i-pb-counter">{{ slideIndex + 1 }} / {{ totalSlides }}</span>
          <span class="s2i-pb-caption">{{ isKo ? activeSlide.captionKo : activeSlide.captionEn }}</span>
        </div>
        <div class="s2i-pb-dots" role="tablist" :aria-label="isKo ? '슬라이드 선택' : 'Select preview slide'">
          <button
            v-for="(slide, idx) in activeTab.slides"
            :key="slide.img"
            type="button"
            class="s2i-pb-dot"
            :class="{ active: idx === slideIndex }"
            :title="isKo ? slide.captionKo : slide.captionEn"
            :aria-label="`${idx + 1} / ${totalSlides}`"
            :aria-current="idx === slideIndex ? 'true' : undefined"
            @click="goToSlide(idx)"
          />
        </div>
      </div>

      <div class="s2i-pb-actions">
        <a
          v-if="!props.app"
          class="s2i-pb-dl-btn"
          :href="withBase(playbookGuide(activeTab, isKo))"
        >
          <span>{{ isKo ? `${activeTab.name} 보기` : activeTab.name }}</span>
          <svg class="s2i-pb-btn-arrow" viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M5 12h14" />
            <path d="m12 5 7 7-7 7" />
          </svg>
        </a>
        <a
          v-else
          class="s2i-pb-dl-btn"
          :href="withBase('/examples/' + activeTab.filename)"
          :download="activeTab.filename"
        >
          <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z" />
            <path d="M14 2v4a2 2 0 0 0 2 2h4" />
            <path d="M12 18v-6" />
            <path d="m9 15 3 3 3-3" />
          </svg>
          <span>{{ isKo ? `${activeTab.ext} 다운로드` : `Download ${activeTab.ext}` }}</span>
        </a>
      </div>
    </div>
  </div>
</template>

<style scoped>
.s2i-pb {
  margin-top: 16px;
  border: 1px solid var(--vp-c-divider);
  border-radius: 12px;
  background: var(--vp-c-bg-soft);
  overflow: hidden;
}

/* 3 Equal-Width Top Tabs */
.s2i-pb-tabs {
  display: flex;
  border-bottom: 1px solid var(--vp-c-divider);
  background: var(--vp-c-bg-soft);
}

.s2i-pb-tab {
  position: relative;
  flex: 1 1 0;
  min-width: 0;
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 9px;
  padding: 13px 16px;
  border: none;
  border-right: 1px solid var(--vp-c-divider);
  background: transparent;
  cursor: pointer;
  color: var(--vp-c-text-2);
  transition: background-color 0.18s ease, color 0.18s ease;
}

.s2i-pb-tab:last-child {
  border-right: none;
}

.s2i-pb-tab::after {
  content: '';
  position: absolute;
  left: 0;
  right: 0;
  bottom: -1px;
  height: 2px;
  background: transparent;
  transition: background-color 0.18s ease;
}

.s2i-pb-tab img {
  width: 20px;
  height: 20px;
  flex-shrink: 0;
  opacity: 0.78;
  transition: opacity 0.18s ease;
}

.s2i-pb-tab:hover img,
.s2i-pb-tab.active img {
  opacity: 1;
}

.s2i-pb-tab-title {
  font-size: 14.5px;
  font-weight: 600;
  color: var(--vp-c-text-1);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.s2i-pb-tab:hover {
  background: var(--vp-c-bg-elv);
}

.s2i-pb-tab.tab-excel.active {
  background: var(--s2i-excel-bg);
}
.s2i-pb-tab.tab-excel.active .s2i-pb-tab-title {
  color: var(--s2i-excel);
}
.s2i-pb-tab.tab-excel.active::after {
  background: var(--s2i-excel-border);
}

.s2i-pb-tab.tab-word.active {
  background: var(--s2i-word-bg);
}
.s2i-pb-tab.tab-word.active .s2i-pb-tab-title {
  color: var(--s2i-word);
}
.s2i-pb-tab.tab-word.active::after {
  background: var(--s2i-word-border);
}

.s2i-pb-tab.tab-ppt.active {
  background: var(--s2i-ppt-bg);
}
.s2i-pb-tab.tab-ppt.active .s2i-pb-tab-title {
  color: var(--s2i-ppt);
}
.s2i-pb-tab.tab-ppt.active::after {
  background: var(--s2i-ppt-border);
}

/* 3:2 Carousel Stage */
.s2i-pb-stage {
  position: relative;
  width: 100%;
  aspect-ratio: 3 / 2;
  background: #141820;
  outline: none;
}

.s2i-pb-img-wrap {
  display: block;
  width: 100%;
  height: 100%;
  padding: 0;
  border: none;
  background: transparent;
  cursor: zoom-in;
}

.s2i-pb-img {
  width: 100%;
  height: 100%;
  object-fit: contain;
  display: block;
  user-select: none;
}

.s2i-pb-nav {
  position: absolute;
  top: 50%;
  transform: translateY(-50%);
  width: 38px;
  height: 38px;
  border-radius: 50%;
  border: 1px solid rgba(255, 255, 255, 0.22);
  background: rgba(15, 23, 42, 0.62);
  color: #f8fafc;
  display: flex;
  align-items: center;
  justify-content: center;
  cursor: pointer;
  backdrop-filter: blur(4px);
  transition: background-color 0.16s ease, border-color 0.16s ease, transform 0.16s ease;
}

.s2i-pb-nav:hover {
  background: rgba(15, 23, 42, 0.88);
  border-color: rgba(255, 255, 255, 0.45);
}

.s2i-pb-prev {
  left: 14px;
}

.s2i-pb-next {
  right: 14px;
}

/* Bottom Footer Bar: Caption + Dots (left) | Action CTA (right) */
.s2i-pb-footer {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  padding: 13px 18px;
  border-top: 1px solid var(--vp-c-divider);
  background: var(--vp-c-bg-soft);
}

.s2i-pb-info {
  display: flex;
  flex-direction: column;
  gap: 8px;
  min-width: 0;
  flex: 1;
}

.s2i-pb-caption-row {
  display: flex;
  align-items: baseline;
  gap: 9px;
  min-width: 0;
}

.s2i-pb-counter {
  font-family: var(--vp-font-family-mono);
  font-size: 12px;
  font-weight: 600;
  color: var(--vp-c-text-3);
  flex-shrink: 0;
}

.s2i-pb-caption {
  font-size: 13.5px;
  line-height: 1.4;
  color: var(--vp-c-text-1);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.s2i-pb-dots {
  display: flex;
  align-items: center;
  gap: 6px;
}

.s2i-pb-dot {
  width: 7px;
  height: 7px;
  padding: 0;
  border: none;
  border-radius: 999px;
  background: var(--vp-c-divider);
  cursor: pointer;
  transition: width 0.2s ease, background-color 0.2s ease;
}

.s2i-pb-dot:hover {
  background: var(--vp-c-text-3);
}

.s2i-pb-dot.active {
  width: 20px;
}

.s2i-pb.is-excel .s2i-pb-dot.active {
  background: var(--s2i-excel-border);
}
.s2i-pb.is-word .s2i-pb-dot.active {
  background: var(--s2i-word-border);
}
.s2i-pb.is-ppt .s2i-pb-dot.active {
  background: var(--s2i-ppt-border);
}

.s2i-pb-actions {
  display: flex;
  align-items: center;
  flex-shrink: 0;
}

.s2i-pb-dl-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 7px;
  padding: 8px 15px;
  border-radius: 8px;
  font-size: 13.5px;
  font-weight: 600;
  text-decoration: none;
  white-space: nowrap;
  border: 1px solid transparent;
  transition: background-color 0.16s ease, border-color 0.16s ease, filter 0.16s ease;
}

.s2i-pb-btn-arrow {
  transition: transform 0.16s ease;
}

.s2i-pb-dl-btn:hover .s2i-pb-btn-arrow {
  transform: translateX(2px);
}

.s2i-pb.is-excel .s2i-pb-dl-btn {
  color: var(--s2i-excel);
  background: var(--s2i-excel-bg);
  border-color: var(--s2i-excel-border);
}

.s2i-pb.is-word .s2i-pb-dl-btn {
  color: var(--s2i-word);
  background: var(--s2i-word-bg);
  border-color: var(--s2i-word-border);
}

.s2i-pb.is-ppt .s2i-pb-dl-btn {
  color: var(--s2i-ppt);
  background: var(--s2i-ppt-bg);
  border-color: var(--s2i-ppt-border);
}

.s2i-pb-dl-btn:hover {
  filter: brightness(1.08);
}

@media (max-width: 767px) {
  .s2i-pb-tab {
    padding: 11px 8px;
    gap: 6px;
  }

  .s2i-pb-tab img {
    width: 18px;
    height: 18px;
  }

  .s2i-pb-tab-title {
    font-size: 13px;
  }

  .s2i-pb-nav {
    width: 32px;
    height: 32px;
  }

  .s2i-pb-prev {
    left: 8px;
  }

  .s2i-pb-next {
    right: 8px;
  }

  .s2i-pb-footer {
    flex-direction: column;
    align-items: stretch;
    gap: 12px;
    padding: 12px 14px;
  }

  .s2i-pb-caption {
    white-space: normal;
  }

  .s2i-pb-actions {
    justify-content: flex-end;
  }
}
</style>
