/**
 * PPTX 엔진 Capability — WO-0002A까지의 정의를 WO-0003A에서 확장한 정본.
 *
 * `engine.ts`와 `document.ts`(Capability Inventory)가 같은 값을 봐야 하므로 별도 모듈에 둔다
 * (engine → document 순환 import 방지).
 */

import type { Capability, UnsupportedHandling } from '@pkpilot0026/contracts';

/** 엔진 수준 Capability — Workbench의 기능 안내·비활성화 판단에 쓴다. */
export const PPTX_CAPABILITY: Capability = {
  documentFormats: ['pptx'],
  supports: [
    { feature: 'slide.inspect', status: 'supported', note: '슬라이드 순서·도형 위치/크기/텍스트 조회' },
    { feature: 'shape.inventory', status: 'supported', note: '도형·그림·표·차트 프레임·그룹·placeholder' },
    { feature: 'text.read', status: 'supported', note: '런 단위 텍스트와 주소(문단/런/표 셀)' },
    { feature: 'text.run', status: 'supported', note: '런 단위 텍스트 치환(파트 내부 구간만)' },
    { feature: 'text.replace', status: 'supported', note: '런 하나 안의 모든 일치 치환. 런 경계 매치는 건너뛰고 보고' },
    { feature: 'text.replace.crossRun', status: 'supported', note: '문단 안 여러 런에 걸친 매치 치환(첫 런 서식 유지)' },
    { feature: 'template.fill', status: 'supported', note: '{{key}} 토큰을 문단 단위로 치환(런 경계 무관)' },
    { feature: 'table.cell.text', status: 'supported', note: '표 셀 텍스트를 table/row/col로 지정' },
    { feature: 'slide.add', status: 'supported', note: '레이아웃 기반 빈 슬라이드 추가(p:sldIdLst·관계·콘텐츠 타입)' },
    { feature: 'slide.duplicate', status: 'supported', note: '슬라이드·관계·노트·차트 복제(미디어는 공유)' },
    { feature: 'slide.delete', status: 'supported', note: '슬라이드·노트 제거. 미디어/차트 파트는 보존' },
    { feature: 'slide.reorder', status: 'supported', note: 'p:sldIdLst 순서 변경(파트 이름 불변)' },
    { feature: 'layout.placeholders', status: 'supported', note: '레이아웃 placeholder 복제(materialize)와 구조 조회' },
    { feature: 'shape.add', status: 'supported', note: '텍스트 상자 추가(R1.0) · 기본 도형 9종 추가(R1.3 pptx.shape.add)' },
    { feature: 'shape.fill', status: 'supported', note: 'R1.3 — 단색 채우기·없음(pptx.shape.setFill). 그라데이션/패턴/그림 채우기는 보존 후 보고' },
    { feature: 'shape.line', status: 'supported', note: 'R1.3 — 선 색·두께·없음(pptx.shape.setLine)' },
    { feature: 'text.format', status: 'supported', note: 'R1.3 — 문단 정렬·런 글꼴/크기/굵기/기울임/밑줄/색(pptx.text.format)' },
    { feature: 'shape.delete', status: 'supported', note: '도형 요소 제거(같은 슬라이드의 다른 도형 보존)' },
    { feature: 'shape.transform', status: 'supported', note: 'a:off/a:ext/rot 수정(그룹 p:grpSp 포함 — R1.2)' },
    { feature: 'group.geometry', status: 'supported', note: 'R1.2 — 그룹 이동·크기, 최상위 그룹 z-order, 그룹 깊은 복제' },
    { feature: 'render.inspect', status: 'supported', note: 'R1.2 — 테마 색·글꼴, placeholder 상속, 문단·런 서식, 표 병합, 그림 배치, 그룹 좌표 변환(읽기 전용)' },
    { feature: 'shape.text', status: 'supported', note: '도형 텍스트 본문 교체(a:bodyPr 유지)' },
    { feature: 'table.row', status: 'supported', note: '행 삽입·삭제(템플릿 행 구조 복제)' },
    { feature: 'notes.text', status: 'supported', note: '발표자 노트 본문 편집(없으면 생성)' },
    { feature: 'image.altText', status: 'supported', note: 'p:cNvPr@descr 수정' },
    { feature: 'image.replace', status: 'supported', note: '그림 관계 대상 파트 바이트 교체(같은 포맷)' },
    { feature: 'chart.inspect', status: 'supported', note: '차트 종류·제목·시리즈 캐시(이름/범주/값) 조회' },
    { feature: 'chart.series', status: 'supported', note: '시리즈 캐시 편집(c:f 수식·임베디드 워크북은 보존)' },
    { feature: 'chart.title', status: 'supported', note: '차트 제목 텍스트 설정/제거' },
    { feature: 'chart.partSplit', status: 'supported', note: '슬라이드 복제 시 차트 파트·임베디드 워크북을 분리' },
    { feature: 'object.reference', status: 'supported', note: '객체별 pkref1 참조 발급·해석·수명주기 판정' },
    { feature: 'batch.execute', status: 'supported', note: '객체/파트 충돌 검사 + all-or-nothing 롤백' },
    { feature: 'transaction', status: 'supported', note: 'begin/apply/commit/abort 단일 Undo 단위' },
    { feature: 'history.undoRedo', status: 'supported', note: '커밋 상태 스택 기반 Undo/Redo' },
    { feature: 'capability.inventory', status: 'supported', note: '함수·Capability·미지원 목록 머신 판독 출력' },
  ],
  preserves: [
    { feature: 'chart.part', status: 'preserved-untouched', note: '차트 편집은 대상 차트 파트만 쓴다' },
    { feature: 'chart.embeddedWorkbook', status: 'preserved-untouched', note: '임베디드 워크북 바이트는 보존(캐시만 갱신)' },
    { feature: 'media.image', status: 'preserved-untouched' },
    { feature: 'theme.master.layout', status: 'preserved-untouched', note: '슬라이드 마스터·테마·레이아웃 파트 바이트 보존' },
    { feature: 'customXml.item', status: 'preserved-untouched' },
    { feature: 'macro.vbaProject', status: 'preserved-untouched', note: '실행하지 않고 식별만 한다' },
    { feature: 'signature.part', status: 'preserved-untouched', note: '_xmlsignatures는 건드리지 않는다' },
  ],
  preservation: 'byte-preserving',
  idempotent: true,
  requiresFullParse: false,
  creates: true,
};

export const PPTX_UNSUPPORTED: UnsupportedHandling = {
  policy: 'preserve-and-report',
  known: [
    'chart.embeddedWorkbookSync',
    'shape.fill.advanced',
    'animation.timeline',
    'smartArt',
    'embedded.ole',
    'layout.utilityPlaceholderMaterialization',
    'slide.noteImage',
    'encrypted.package',
  ],
  reportIn: 'meta.unsupported',
};
