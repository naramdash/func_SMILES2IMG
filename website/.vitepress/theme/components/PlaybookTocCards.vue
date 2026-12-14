<script setup lang="ts">
import { withBase } from 'vitepress'
import { useLocale } from '../useLocale'
import { playbooks, playbookGuide } from '../playbooks'

const isKo = useLocale()
</script>

<template>
  <div
    class="s2i-pb-toc vp-raw"
    :aria-label="isKo ? 'Office 앱별 Playbook 가이드 이동' : 'Choose an Office Playbook guide'"
  >
    <a
      v-for="card in playbooks"
      :key="card.id"
      class="s2i-pb-toc-card"
      :class="`s2i-pb-toc-${card.id}`"
      :href="withBase(playbookGuide(card, isKo))"
    >
      <span class="s2i-pb-toc-head">
        <img :src="withBase(card.icon)" alt="" width="18" height="18" aria-hidden="true" />
        <span>{{ card.shortName }}</span>
        <span class="s2i-pb-toc-arrow" aria-hidden="true">→</span>
      </span>
      <span class="s2i-pb-toc-meta">{{ isKo ? card.metaKo : card.metaEn }}</span>
    </a>
  </div>
</template>

<style scoped>
.s2i-pb-toc {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 12px;
  margin: 20px 0 24px;
}

.s2i-pb-toc-card {
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: 13px 15px;
  border-radius: 12px;
  border: 1px solid var(--vp-c-divider);
  background-color: var(--vp-c-bg-soft);
  text-decoration: none;
  transition: border-color 0.2s ease, background-color 0.2s ease, transform 0.2s ease;
}

.s2i-pb-toc-card:hover {
  text-decoration: none;
  transform: translateY(-1px);
}

.s2i-pb-toc-head {
  display: flex;
  align-items: center;
  gap: 8px;
  font-weight: 600;
  font-size: 15px;
  line-height: 1.3;
}

.s2i-pb-toc-head img {
  width: 18px;
  height: 18px;
  flex-shrink: 0;
  display: inline-block;
  margin: 0;
}

.s2i-pb-toc-arrow {
  margin-left: auto;
  font-size: 14px;
  color: var(--vp-c-text-3);
  transition: transform 0.2s ease, color 0.2s ease;
}

.s2i-pb-toc-card:hover .s2i-pb-toc-arrow {
  transform: translateX(3px);
}

.s2i-pb-toc-meta {
  font-size: 12.5px;
  line-height: 1.4;
  color: var(--vp-c-text-2);
}

.s2i-pb-toc-excel .s2i-pb-toc-head {
  color: var(--s2i-excel);
}
.s2i-pb-toc-excel:hover {
  border-color: var(--s2i-excel-border);
  background-color: var(--s2i-excel-bg);
}
.s2i-pb-toc-excel:hover .s2i-pb-toc-arrow {
  color: var(--s2i-excel);
}

.s2i-pb-toc-word .s2i-pb-toc-head {
  color: var(--s2i-word);
}
.s2i-pb-toc-word:hover {
  border-color: var(--s2i-word-border);
  background-color: var(--s2i-word-bg);
}
.s2i-pb-toc-word:hover .s2i-pb-toc-arrow {
  color: var(--s2i-word);
}

.s2i-pb-toc-ppt .s2i-pb-toc-head {
  color: var(--s2i-ppt);
}
.s2i-pb-toc-ppt:hover {
  border-color: var(--s2i-ppt-border);
  background-color: var(--s2i-ppt-bg);
}
.s2i-pb-toc-ppt:hover .s2i-pb-toc-arrow {
  color: var(--s2i-ppt);
}

@media (max-width: 720px) {
  .s2i-pb-toc {
    grid-template-columns: 1fr;
  }
}
</style>
