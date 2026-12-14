import { defineConfig, postcssIsolateStyles } from 'vitepress'
import { createSidebar } from './nav-config'
import packageInfo from '../package.json'

const releaseTag = `v${packageInfo.version}`
const releaseUrl = `https://github.com/naramdash/func_SMILES2IMG/releases/tag/${releaseTag}`

const navApp = (app: 'excel' | 'word' | 'powerpoint', label: string) =>
  `<span class="s2i-nav-app s2i-nav-${app}"><img src="/func_SMILES2IMG/icons/${app}.svg" alt="" width="15" height="15" aria-hidden="true" /><span>${label}</span></span>`

export default defineConfig({
  title: 'func_SMILES2IMG',
  description: 'Free & Open-Source Chemical Structure & 3D Protein Add-in Suite for Microsoft Excel, Word, and PowerPoint (func_SMILES2IMG)',
  base: '/func_SMILES2IMG/',
  cleanUrls: true,
  lastUpdated: true,
  srcExclude: ['**/node_modules/**'],

  head: [
    ['link', { rel: 'icon', type: 'image/svg+xml', href: '/func_SMILES2IMG/favicon.svg' }],
    ['link', { rel: 'alternate icon', type: 'image/png', sizes: '64x64', href: '/func_SMILES2IMG/favicon.png' }]
  ],

  locales: {
    root: {
      label: 'English',
      lang: 'en',
      title: 'func_SMILES2IMG',
      description: 'Free & Open-Source Chemical Structure & 3D Protein Add-in Suite for Microsoft Excel, Word, and PowerPoint (func_SMILES2IMG)',
      themeConfig: {
        outline: {
          level: [2, 3],
          label: 'On this page'
        },
        docFooter: {
          prev: 'Previous Page',
          next: 'Next Page'
        },
        nav: [
          { text: 'Guide', link: '/guide/', activeMatch: '^/guide/' },
          { text: navApp('excel', 'Excel'), link: '/excel/', activeMatch: '^/excel/' },
          { text: navApp('word', 'Word'), link: '/word/', activeMatch: '^/word/' },
          { text: navApp('powerpoint', 'PowerPoint'), link: '/powerpoint/', activeMatch: '^/powerpoint/' },
          { text: 'Editor', link: '/editor/', activeMatch: '^/editor/' },
          {
            text: releaseTag,
            items: [
              {
                text: `${packageInfo.version.includes('-') ? 'Preview Release' : 'Release'} (${releaseTag})`,
                link: releaseUrl
              },
              {
                text: 'Stable Release (v1.9.1)',
                link: 'https://github.com/naramdash/func_SMILES2IMG/releases/tag/v1.9.1'
              },
              {
                text: 'All Releases',
                link: 'https://github.com/naramdash/func_SMILES2IMG/releases'
              },
              {
                text: 'Issue Tracker & Feedback',
                link: 'https://github.com/naramdash/func_SMILES2IMG/issues'
              }
            ]
          }
        ],
        sidebar: createSidebar("en"),
        editLink: {
          pattern: 'https://github.com/naramdash/func_SMILES2IMG/edit/dev/website/:path',
          text: 'Edit this page on GitHub'
        },
        footer: {
          message: 'Released under the MIT License.',
          copyright: 'Copyright © 2026 KimJuho. Powered by RDKit, EPAM Indigo, Ketcher & Mol*.'
        }
      }
    },
    ko: {
      label: '한국어',
      lang: 'ko',
      link: '/ko/',
      title: 'func_SMILES2IMG',
      description: 'Microsoft Excel, Word, PowerPoint용 무료 오픈소스 화학 구조식 & 3D 단백질 추가 기능 (func_SMILES2IMG)',
      themeConfig: {
        outline: {
          level: [2, 3],
          label: '이 페이지 목차'
        },
        docFooter: {
          prev: '이전 문서',
          next: '다음 문서'
        },
        nav: [
          { text: '가이드', link: '/ko/guide/', activeMatch: '^/ko/guide/' },
          { text: navApp('excel', 'Excel'), link: '/ko/excel/', activeMatch: '^/ko/excel/' },
          { text: navApp('word', 'Word'), link: '/ko/word/', activeMatch: '^/ko/word/' },
          { text: navApp('powerpoint', 'PowerPoint'), link: '/ko/powerpoint/', activeMatch: '^/ko/powerpoint/' },
          { text: '편집기', link: '/ko/editor/', activeMatch: '^/ko/editor/' },
          {
            text: releaseTag,
            items: [
              {
                text: `${packageInfo.version.includes('-') ? '프리뷰 릴리스' : '정식 릴리스'} (${releaseTag})`,
                link: releaseUrl
              },
              {
                text: '안정 릴리스 (v1.9.1)',
                link: 'https://github.com/naramdash/func_SMILES2IMG/releases/tag/v1.9.1'
              },
              {
                text: '전체 버전 릴리스 목록',
                link: 'https://github.com/naramdash/func_SMILES2IMG/releases'
              },
              {
                text: '버그 제보 및 기능 제안 (Issues)',
                link: 'https://github.com/naramdash/func_SMILES2IMG/issues'
              }
            ]
          }
        ],
        sidebar: createSidebar("ko"),
        editLink: {
          pattern: 'https://github.com/naramdash/func_SMILES2IMG/edit/dev/website/:path',
          text: 'GitHub에서 이 문서 편집'
        },
        footer: {
          message: 'MIT 라이선스에 따라 제공됩니다.',
          copyright: 'Copyright © 2026 KimJuho. Powered by RDKit, EPAM Indigo, Ketcher & Mol*.'
        }
      }
    }
  },

  themeConfig: {
    logo: {
      light: '/logo-light.svg',
      dark: '/logo-dark.svg',
      alt: 'func_SMILES2IMG'
    },
    socialLinks: [
      { icon: 'github', link: 'https://github.com/naramdash/func_SMILES2IMG' }
    ],
    search: {
      provider: 'local'
    }
  },

  vite: {
    css: {
      postcss: {
        plugins: [
          postcssIsolateStyles({
            includeFiles: [/vp-doc\.css/, /base\.css/]
          })
        ]
      }
    },
    server: {
      allowedHosts: true
    }
  }
})
