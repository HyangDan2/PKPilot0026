/**
 * DOCX 엔진 Capability — WO-0003A 확장 정본.
 *
 * `engine.ts`와 `document.ts`(Capability Inventory)가 같은 값을 보도록 분리했다
 * (engine → document 순환 import 방지).
 */

import type { Capability, UnsupportedHandling } from '@pkpilot0026/contracts';

export const DOCX_CAPABILITY: Capability = {
  documentFormats: ['docx'],
  supports: [
    { feature: 'text.run', status: 'supported', note: '문단·표 셀 런 텍스트 치환' },
    { feature: 'text.replace.crossRun', status: 'supported', note: '문단 안 여러 런에 걸친 매치 치환(첫 런 서식 유지)' },
    { feature: 'template.fill', status: 'supported', note: '{{key}} 토큰을 본문·머리글·바닥글에서 치환' },
    { feature: 'paragraph.insert', status: 'supported', note: '본문 직계 문단 삽입(스타일 id 선택)' },
    { feature: 'paragraph.delete', status: 'supported', note: '본문 문단 삭제(섹션 나누기·rich content 제외)' },
    { feature: 'paragraph.setText', status: 'supported', note: '문단 전체 텍스트 교체(첫 런 rPr 유지)' },
    { feature: 'section.pageLayout', status: 'supported', note: 'w:pgSz·w:pgMar 수정(크기·방향·여백)' },
    { feature: 'section.columns', status: 'supported', note: 'w:cols 다단 설정(열 수·간격·구분선)' },
    { feature: 'section.pageNumbering', status: 'supported', note: 'w:pgNumType 시작 번호·형식' },
    { feature: 'headerFooter.create', status: 'supported', note: '섹션에 머리글/바닥글 파트를 만들고 참조를 건다' },
    { feature: 'headerFooter.remove', status: 'supported', note: '섹션 참조 제거(파트는 보존)' },
    { feature: 'table.cell.text', status: 'supported', note: '표 셀 텍스트 설정' },
    { feature: 'table.row', status: 'supported', note: '행 삽입·삭제(템플릿 행 복제)' },
    { feature: 'table.column.basic', status: 'supported', note: 'R1.3 — 열 삽입·삭제(병합 그리드(gridSpan·vMerge) 없는 단순 표)' },
    { feature: 'paragraph.format', status: 'supported', note: 'R1.3 — 문단 정렬·스타일·런 글꼴/크기/굵기/기울임/밑줄/색(docx.paragraph.format)' },
    { feature: 'pageBreak', status: 'supported', note: 'R1.3 — 페이지 나누기 문단 삽입(docx.pageBreak.insert)' },
    { feature: 'headerFooter.text', status: 'supported', note: '섹션 참조(role/type)로 머리글/바닥글 런 지정' },
    { feature: 'image.replace', status: 'supported', note: 'word/media 파트 바이트 교체(같은 포맷)' },
    { feature: 'render.inspect', status: 'supported', note: 'R1.2 — docDefaults·스타일 체인·번호·테마 해석, 문단·런 서식, 표, 그림 배치(읽기 전용)' },
    { feature: 'object.reference', status: 'supported', note: '객체별 pkref1 참조 발급·해석·수명주기 판정' },
    { feature: 'batch.execute', status: 'supported', note: '객체/파트 충돌 검사 + all-or-nothing 롤백' },
    { feature: 'transaction', status: 'supported', note: 'begin/apply/commit/abort 단일 Undo 단위' },
    { feature: 'history.undoRedo', status: 'supported', note: '커밋 상태 스택 기반 Undo/Redo' },
    { feature: 'capability.inventory', status: 'supported', note: '함수·Capability·미지원 목록 머신 판독 출력' },
  ],
  preserves: [
    { feature: 'style.definition', status: 'preserved-untouched' },
    { feature: 'numbering.definition', status: 'preserved-untouched' },
    { feature: 'media.image', status: 'preserved-untouched' },
    { feature: 'footnote.text', status: 'preserved-untouched' },
    { feature: 'theme.part', status: 'preserved-untouched' },
    { feature: 'customXml.item', status: 'preserved-untouched' },
    { feature: 'macro.vbaProject', status: 'preserved-untouched', note: '실행하지 않고 식별만 한다' },
  ],
  preservation: 'byte-preserving',
  idempotent: true,
  requiresFullParse: false,
  creates: true,
};

export const DOCX_UNSUPPORTED: UnsupportedHandling = {
  policy: 'preserve-and-report',
  known: [
    'style.edit',
    'numbering.edit',
    'table.column',
    'footnote.edit',
    'comment.text',
    'formField.edit',
    'headerFooter.utilityField',
    'document.protection',
  ],
  reportIn: 'meta.unsupported',
};
