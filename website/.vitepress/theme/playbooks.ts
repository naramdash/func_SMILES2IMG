export type AppId = 'excel' | 'word' | 'ppt'

interface SlideItem {
  img: string
  captionEn: string
  captionKo: string
}

interface PlaybookTab {
  id: AppId
  name: string
  shortName: string
  icon: string
  ext: string
  filename: string
  guide: string
  metaEn: string
  metaKo: string
  slides: SlideItem[]
}

export const playbooks: PlaybookTab[] = [
  {
    id: 'excel',
    name: 'Excel Playbook',
    shortName: 'Excel',
    icon: '/icons/excel.svg',
    ext: '.xlsx',
    filename: 'func_SMILES2IMG_Excel_Playbook.xlsx',
    guide: '/excel/playbook',
    metaEn: '10 tabs · .xlsx · 22 formulas',
    metaKo: '10개 탭 · .xlsx · 22개 함수',
    slides: [
      {
        img: '/examples/previews/excel-01.webp',
        captionEn: 'Tab 0 · Start Here — Interactive sandbox & roadmap',
        captionKo: '탭 0 · 시작하기 — 체험 샌드박스 및 학습 로드맵'
      },
      {
        img: '/examples/previews/excel-02.webp',
        captionEn: 'Tab 1 · Structure Rendering — Name, CAS, SMILES & InChI to 2D',
        captionKo: '탭 1 · 구조 렌더링 — 이름·CAS·SMILES·InChI 2D 자동 변환'
      },
      {
        img: '/examples/previews/excel-03.webp',
        captionEn: 'Tab 2 · Properties & 3D — 14-col physicochemical & 3D KPIs',
        captionKo: '탭 2 · 분자 물성 & 3D — 14열 물성 및 3D 복잡도 지표'
      },
      {
        img: '/examples/previews/excel-04.webp',
        captionEn: 'Tab 3 · SAR & SMARTS — SMARTS alerts, [highlight] arg & LogP/TPSA triage',
        captionKo: '탭 3 · SAR & SMARTS — 부분구조 하이라이트([highlight]) 및 LogP·TPSA 선별'
      },
      {
        img: '/examples/previews/excel-05.webp',
        captionEn: 'Tab 4 · Notation Conversions — InChI/InChIKey & deduplication',
        captionKo: '탭 4 · 표기법 변환 — InChI·InChIKey 표준화 및 중복 검출'
      },
      {
        img: '/examples/previews/excel-06.webp',
        captionEn: 'Tab 5 · Styles & Transforms — ACS B&W, dark mode & 23 key=value presets',
        captionKo: '탭 5 · 스타일 & 변환 — 학술지 흑백·다크모드 등 23종 key=value 프리셋'
      },
      {
        img: '/examples/previews/excel-07.webp',
        captionEn: 'Tab 6 · Reaction SMILES — >> / >reagent> schemes & InChI bridge',
        captionKo: '탭 6 · 반응식 (Reaction SMILES) — >> / >촉매> 반응식 및 InChI 브리지'
      },
      {
        img: '/examples/previews/excel-08.webp',
        captionEn: 'Tab 7 · Real-World Workflows — Stoichiometry & hit-to-lead triage',
        captionKo: '탭 7 · 실전 워크플로우 — 화학양론 계산기 및 Hit-to-Lead 선별표'
      },
      {
        img: '/examples/previews/excel-09.webp',
        captionEn: 'Tab 8 · Legacy Excel (.FLOAT) — Excel 2016–2021 floating shapes',
        captionKo: '탭 8 · 구버전 Excel (.FLOAT) — Excel 2016–2021 호환 부동 도형'
      },
      {
        img: '/examples/previews/excel-10.webp',
        captionEn: 'Tab 9 · Ribbon & Reference — Complete 22-function offline reference',
        captionKo: '탭 9 · 리본 · 레퍼런스 — 22종 전체 함수 및 오프라인 해결 가이드'
      }
    ]
  },
  {
    id: 'word',
    name: 'Word Playbook',
    shortName: 'Word',
    icon: '/icons/word.svg',
    ext: '.docx',
    filename: 'func_SMILES2IMG_Word_Playbook.docx',
    guide: '/word/playbook',
    metaEn: '6 pages · .docx · live metadata',
    metaKo: '6페이지 · .docx · 라이브 메타데이터',
    slides: [
      {
        img: '/examples/previews/word-01.webp',
        captionEn: 'Page 1 of 6 · Cover Banner, Quick Guide & [SMILES] Ribbon Reference Table',
        captionKo: '1 / 6쪽 · 표지 배너, 실습 안내 및 [SMILES] 리본·우클릭 메뉴 요약표'
      },
      {
        img: '/examples/previews/word-02.webp',
        captionEn: 'Page 2 of 6 · Ch. 1 Inline 2D Structures & Text-to-Structure Conversion Lab',
        captionKo: '2 / 6쪽 · 1장 본문 인라인 2D 구조식 및 텍스트 제자리 변환 실습'
      },
      {
        img: '/examples/previews/word-03.webp',
        captionEn: 'Page 3 of 6 · Ch. 2 Journal Compound Summary & SAR Table + Molecule Info',
        captionKo: '3 / 6쪽 · 2장 학술지 화합물 요약·SAR 표 및 Molecule Info 물성 추출'
      },
      {
        img: '/examples/previews/word-04.webp',
        captionEn: 'Page 4 of 6 · Ch. 3 Multi-Step Organic Reaction Schemes (Lossless KET)',
        captionKo: '4 / 6쪽 · 3장 다단계 유기 합성 반응식 (무손실 KET 메타데이터)'
      },
      {
        img: '/examples/previews/word-05.webp',
        captionEn: 'Page 5 of 6 · Ch. 4 Mol* 3D Macromolecular Target Figure (PDB: 1CRN)',
        captionKo: '5 / 6쪽 · 4장 Mol* 3D 단백질 구조 Figure (PDB: 1CRN Crambin)'
      },
      {
        img: '/examples/previews/word-06.webp',
        captionEn: 'Page 6 of 6 · Ch. 5 ACS B&W Style Presets, Vector SVG / CDXML & Troubleshooting',
        captionKo: '6 / 6쪽 · 5장 학술지 흑백 스타일 프리셋(Style Presets), 벡터 SVG·CDXML 및 문제 해결'
      }
    ]
  },
  {
    id: 'ppt',
    name: 'PowerPoint Playbook',
    shortName: 'PowerPoint',
    icon: '/icons/powerpoint.svg',
    ext: '.pptx',
    filename: 'func_SMILES2IMG_PowerPoint_Playbook.pptx',
    guide: '/powerpoint/playbook',
    metaEn: '8 slides · .pptx · dark mode',
    metaKo: '8슬라이드 · .pptx · 다크 모드',
    slides: [
      {
        img: '/examples/previews/ppt-01.webp',
        captionEn: 'Slide 1 · Dark-Mode Conference Deck Cover & Hands-On Roadmap',
        captionKo: '슬라이드 1 · 다크모드 학회 발표 표지 및 실습 구성 안내'
      },
      {
        img: '/examples/previews/ppt-02.webp',
        captionEn: 'Slide 2 · Complete PowerPoint [SMILES] Ribbon & Right-Click Menu Map',
        captionKo: '슬라이드 2 · PowerPoint [SMILES] 리본 및 3단계 우클릭 메뉴 요약표'
      },
      {
        img: '/examples/previews/ppt-03.webp',
        captionEn: 'Slide 3 · TextBox Conversion Lab (SMILES / Name / Chiral)',
        captionKo: '슬라이드 3 · 텍스트 상자 구조 변환 실습 (SMILES · 이름 · 카이랄)'
      },
      {
        img: '/examples/previews/ppt-04.webp',
        captionEn: 'Slide 4 · 4-Card Lead Screening Grid with Dark-Mode Structures',
        captionKo: '슬라이드 4 · 투명 다크모드 4-카드 후보물질 스크리닝 레이아웃'
      },
      {
        img: '/examples/previews/ppt-05.webp',
        captionEn: 'Slide 5 · Double-Click Editable KET Reaction Mechanism Slide',
        captionKo: '슬라이드 5 · 더블클릭 편집 가능한 KET 반응 메커니즘 슬라이드'
      },
      {
        img: '/examples/previews/ppt-06.webp',
        captionEn: 'Slide 6 · Embedded Mol* 3D Protein Target (1CRN) & .glb Model',
        captionKo: '슬라이드 6 · 임베드 Mol* 3D 단백질 표적(1CRN) 및 .glb 회전 모델'
      },
      {
        img: '/examples/previews/ppt-07.webp',
        captionEn: 'Slide 7 · Q&A Molecule Info & Style Presets Switching',
        captionKo: '슬라이드 7 · 발표 Q&A용 분자 물성 조회 및 스타일 일괄 변환 실습'
      },
      {
        img: '/examples/previews/ppt-08.webp',
        captionEn: 'Slide 8 · Sharing Decks, A0 Poster Vector SVG / CDXML & Troubleshooting',
        captionKo: '슬라이드 8 · macOS/발표장 공유, A0 포스터 벡터 SVG·CDXML 및 문제 해결'
      }
    ]
  }
]

export function playbookGuide(tab: PlaybookTab, isKo: boolean) {
  return (isKo ? '/ko' : '') + tab.guide
}
