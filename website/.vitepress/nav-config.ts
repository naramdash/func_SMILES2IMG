type Locale = 'en' | 'ko'
type Label = string | readonly [en: string, ko: string]

interface NavigationItem {
  label: Label
  path?: string
  kind?: 'jump' | 'app' | 'category' | 'group' | 'function'
  icon?: string
  collapsed?: boolean
  children?: NavigationItem[]
}

const sidebarJump = (label: string, link: string) => ({
  text: `<span class="s2i-sb-jump"><span>${label}</span><svg class="s2i-sb-jump-icon" viewBox="0 0 24 24" width="13" height="13" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12h14"/><path d="m12 5 7 7-7 7"/></svg></span>`,
  docFooterText: label,
  link
})

const sidebarIconJump = (iconFile: string, label: string, link: string) => ({
  text: `<span class="s2i-sb-jump s2i-sb-app"><img src="/func_SMILES2IMG/icons/${iconFile}" alt="" width="15" height="15" aria-hidden="true" /><span>${label}</span><svg class="s2i-sb-jump-icon" viewBox="0 0 24 24" width="13" height="13" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12h14"/><path d="m12 5 7 7-7 7"/></svg></span>`,
  docFooterText: label,
  link
})

const sidebarCategoryJump = (label: string, link: string) => ({
  text: `<span class="s2i-sb-jump s2i-sb-cat-jump"><span>${label}</span><svg class="s2i-sb-jump-icon" viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12h14"/><path d="m12 5 7 7-7 7"/></svg></span>`,
  docFooterText: label,
  link,
  items: []
})

const sidebarGroupIcon = (iconFile: string, label: string) =>
  `<span class="s2i-sb-group-icon"><img src="/func_SMILES2IMG/icons/${iconFile}" alt="" width="15" height="15" aria-hidden="true" /><span>${label}</span></span>`

const sidebarMathF = (label: string) =>
  `<math><mi>f</mi></math>: ${label}`

const sections: Record<string, NavigationItem[]> = {
  "/guide/": [
    { label: ["Guide", "가이드"], collapsed: false, children: [
      { label: ["Introduction", "소개"], path: "/guide/" },
      { label: ["Installation", "설치"], path: "/guide/install" },
      { label: ["Getting Started", "시작하기"], path: "/guide/getting-started" },
      { label: ["Playbooks", "예제 파일"], path: "/guide/playbooks" },
      { label: ["Enterprise Offline Lock", "기업 오프라인 잠금"], path: "/guide/enterprise-policy" }
    ] },
    { label: ["Office Apps", "Office 앱"], collapsed: false, children: [
      { label: "Excel", path: "/excel/", kind: "app", icon: "excel.svg" },
      { label: "Word", path: "/word/", kind: "app", icon: "word.svg" },
      { label: "PowerPoint", path: "/powerpoint/", kind: "app", icon: "powerpoint.svg" }
    ] },
    { label: ["Editor", "편집기"], collapsed: false, children: [
      { label: "Ketcher (2D)", path: "/editor/", kind: "app", icon: "ketcher.png" },
      { label: "Mol* (3D)", path: "/editor/molstar", kind: "app", icon: "molstar.png" },
      { label: ["Style & Export", "스타일 & 출력"], path: "/editor/publishing", kind: "jump" }
    ] },
    { label: ["Troubleshooting", "트러블슈팅"], collapsed: true, children: [
      { label: ["Installation Blocks", "설치 보안 차단"], path: "/guide/troubleshooting/install" },
      { label: ["Missing Ribbon Tab", "리본 탭 미표시"], path: "/guide/troubleshooting/ribbon-tab" },
      { label: ["Document Sharing", "문서 공유"], path: "/guide/troubleshooting/document-sharing" },
      { label: "FAQ", path: "/guide/faq" }
    ] }
  ],
  "/excel/": [
    { label: ["Install", "설치"], path: "/guide/install", kind: "category" },
    { label: ["Getting Started", "시작하기"], collapsed: false, children: [
      { label: ["Overview", "개요"], path: "/excel/" },
      { label: ["Playbook (.xlsx)", "예제 파일 (.xlsx)"], path: "/excel/playbook" },
      { label: ["Use Cases", "활용 사례"], path: "/excel/use-cases" },
      { label: ["All 22 Functions", "22개 함수 전체 개요"], path: "/excel/formulas" }
    ] },
    { label: ["Structure Images", "구조식 이미지"], kind: "function", collapsed: false, children: [
      { label: ["SMILES, InChI", "SMILES · InChI"], path: "/excel/structures" },
      { label: ["Names, Solvents, CAS", "시약명 · 용매 · CAS"], path: "/excel/name-cas" },
      { label: ["Reaction SMILES", "반응식 (Reaction SMILES)"], path: "/excel/reactions" },
      { label: ["Styles & Highlights", "스타일 · 하이라이트"], path: "/excel/styles-reactions" },
      { label: ["Legacy Excel (.FLOAT)", "구버전 Excel (.FLOAT)"], path: "/excel/legacy-float" }
    ] },
    { label: ["Properties & 3D", "물성 · 3D 지표"], kind: "function", collapsed: false, children: [
      { label: ["Formula, MW, Exact Mass", "화학식 · 분자량 · 정밀질량"], path: "/excel/properties" },
      { label: ["LogP, TPSA & 3D", "LogP · TPSA · 3D"], path: "/excel/lipinski-adme" }
    ] },
    { label: ["SAR & Identifiers", "SAR · 식별자"], kind: "function", collapsed: false, children: [
      { label: ["Substructure Search", "부분구조 검색 (SMARTS)"], path: "/excel/sar" },
      { label: ["Identifier Conversion", "표기법 변환 · InChIKey"], path: "/excel/data-sdf" }
    ] },
    { label: ["Sheet Tools & 3D", "시트 도구 · 3D"], collapsed: false, children: [
      { label: ["Style Presets, TSV, 3D", "스타일 프리셋 · TSV · 3D"], path: "/excel/tools-export" },
      { label: ["Ribbon & Context Menus", "리본 · 우클릭 메뉴"], path: "/excel/ribbon" }
    ] },
    { label: ["Troubleshooting", "트러블슈팅"], collapsed: true, children: [
      { label: ["Formula Errors", "수식 오류"], path: "/excel/troubleshooting/formula-errors" },
      { label: ["Image Sizing & .FLOAT", "이미지 크기 · .FLOAT"], path: "/excel/troubleshooting/image-sizing" }
    ] }
  ],
  "/word/": [
    { label: ["Install", "설치"], path: "/guide/install", kind: "category" },
    { label: ["Getting Started", "시작하기"], collapsed: false, children: [
      { label: ["Overview", "개요"], path: "/word/" },
      { label: ["Playbook (.docx)", "예제 파일 (.docx)"], path: "/word/playbook" },
      { label: ["Use Cases", "활용 사례"], path: "/word/use-cases" }
    ] },
    { label: ["Manuscript Workflows", "논문 · 보고서 실전 가이드"], collapsed: false, children: [
      { label: ["1. 2D Structures & Reaction Schemes", "1. 2D 구조식 · 반응식 작성"], path: "/word/structures" },
      { label: ["2. SAR Tables & Experimental Properties", "2. 화합물 표(SAR) & 실험 물성(SI)"], path: "/word/tables-properties" },
      { label: ["3. 3D Protein Figures (Mol*)", "3. 3D 단백질 Figure (Mol*)"], path: "/word/3d-figures" },
      { label: ["4. Journal Finish, SVG, Sharing", "4. 투고 마감 · 벡터 SVG · 공동저자 공유"], path: "/word/publishing" }
    ] },
    { label: ["Reference", "레퍼런스"], collapsed: false, children: [
      { label: ["Ribbon & Context Menus", "리본 · 우클릭 메뉴"], path: "/word/reference" }
    ] },
    { label: ["Troubleshooting", "트러블슈팅"], collapsed: true, children: [
      { label: ["Double-Click & Editing", "더블클릭 · 재편집"], path: "/word/troubleshooting/double-click" },
      { label: ["Table Clipping & Style Presets", "표 잘림 · 스타일 프리셋"], path: "/word/troubleshooting/table-layout" }
    ] }
  ],
  "/powerpoint/": [
    { label: ["Install", "설치"], path: "/guide/install", kind: "category" },
    { label: ["Getting Started", "시작하기"], collapsed: false, children: [
      { label: ["Overview", "개요"], path: "/powerpoint/" },
      { label: ["Playbook (.pptx)", "예제 파일 (.pptx)"], path: "/powerpoint/playbook" },
      { label: ["Use Cases", "활용 사례"], path: "/powerpoint/use-cases" }
    ] },
    { label: ["Slide & Poster Workflows", "발표 · 포스터 실전 가이드"], collapsed: false, children: [
      { label: ["1. 2D Structures & Reaction Slides", "1. 2D 구조식 · 반응식 슬라이드"], path: "/powerpoint/slides-structures" },
      { label: ["2. Dark Mode, Cards, Deck Restyle", "2. 다크 모드 · 후보 카드 · 덱 테마 전환"], path: "/powerpoint/dark-mode" },
      { label: ["3. 360° 3D Protein Slides (Mol* & Morph)", "3. 360° 3D 단백질 발표 (Mol* & 모핑)"], path: "/powerpoint/3d-proteins" },
      { label: ["4. A0 Posters (SVG), Q&A, Podium Sharing", "4. A0 포스터(SVG) · Q&A · 발표장 공유"], path: "/powerpoint/publishing-qa" }
    ] },
    { label: ["Reference", "레퍼런스"], collapsed: false, children: [
      { label: ["Ribbon & Context Menus", "리본 · 우클릭 메뉴"], path: "/powerpoint/reference" }
    ] },
    { label: ["Troubleshooting", "트러블슈팅"], collapsed: true, children: [
      { label: ["Dark Slides & Grouped Shapes", "다크 슬라이드 · 그룹 도형"], path: "/powerpoint/troubleshooting/dark-slides" },
      { label: ["3D Models & Double-Click", "3D 모델 · 더블클릭 편집"], path: "/powerpoint/troubleshooting/3d-editing" }
    ] }
  ],
  "/editor/": [
    { label: ["Install", "설치"], path: "/guide/install", kind: "category" },
    { label: "Ketcher (2D)", kind: "group", icon: "ketcher.png", collapsed: false, children: [
      { label: ["2D Sketcher & Reaction Schemes", "2D 구조·반응식 편집기"], path: "/editor/" },
      { label: ["Ketcher Official Website", "Ketcher 공식 웹사이트"], path: "https://lifescience.opensource.epam.com/ketcher/" },
      { label: ["Ketcher User Manual", "Ketcher 공식 사용자 가이드"], path: "https://github.com/epam/ketcher/blob/master/documentation/help.md" },
      { label: "Ketcher GitHub", path: "https://github.com/epam/ketcher" }
    ] },
    { label: "Mol* (3D)", kind: "group", icon: "molstar.png", collapsed: false, children: [
      { label: ["3D Protein Viewer & GLB Models", "3D 단백질 뷰어 & GLB 모델"], path: "/editor/molstar" },
      { label: ["Mol* Official Website", "Mol* 공식 웹사이트"], path: "https://molstar.org/" },
      { label: ["Mol* Viewer Guide", "Mol* 뷰어 공식 가이드"], path: "https://molstar.org/viewer-docs/" },
      { label: ["RCSB PDB Search", "RCSB PDB 단백질 검색"], path: "https://www.rcsb.org/" }
    ] },
    { label: ["Style & Export", "스타일 & 출력"], collapsed: false, children: [
      { label: ["ACS B&W Style Presets, SVG, Property Tables", "투고용 ACS 흑백 변환 · SVG · 물성 표 복사"], path: "/editor/publishing" }
    ] },
    { label: ["Troubleshooting", "트러블슈팅"], collapsed: true, children: [
      { label: ["WebView2 Loading", "WebView2 로딩 오류"], path: "/editor/troubleshooting/webview2-loading" },
      { label: ["Offline PDB Files", "오프라인 PDB 파일"], path: "/editor/troubleshooting/offline-pdb" }
    ] }
  ]
}

export function createSidebar(locale: Locale) {
  const prefix = locale === 'ko' ? '/ko' : ''
  const labelIndex = locale === 'ko' ? 1 : 0

  function localize(item: NavigationItem): {
    text: string
    link?: string
    docFooterText?: string
    target?: '_blank'
    rel?: string
    collapsed?: boolean
    items?: ReturnType<typeof localize>[]
  } {
    const text = typeof item.label === 'string' ? item.label : item.label[labelIndex]
    const link = item.path?.startsWith('/') ? prefix + item.path : item.path
    if (item.kind === 'jump' && link) return sidebarJump(text, link)
    if (item.kind === 'app' && item.icon && link) return sidebarIconJump(item.icon, text, link)
    if (item.kind === 'category' && link) return sidebarCategoryJump(text, link)
    return {
      text: item.kind === 'group' && item.icon ? sidebarGroupIcon(item.icon, text)
        : item.kind === 'function' ? sidebarMathF(text) : text,
      ...(link ? { link } : {}),
      ...(link?.startsWith('https://') ? { target: '_blank' as const, rel: 'noopener noreferrer' } : {}),
      ...(item.collapsed === undefined ? {} : { collapsed: item.collapsed }),
      ...(item.children ? { items: item.children.map(localize) } : {})
    }
  }

  return Object.fromEntries(Object.entries(sections).map(([path, items]) => [prefix + path, items.map(localize)]))
}
