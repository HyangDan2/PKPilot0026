/**
 * 선택 객체 도구 — PPTX 15종·DOCX 13종 계약 함수를 UI에 배선한다 (B208).
 *
 * 각 도구는 `functionId`와 요청 빌더만 갖는다. 실행은 `OfficeDocument.execute`가 하고,
 * 결과(`ExecutionResult`)의 `meta.changedParts`·`unsupported`를 그대로 보여 준다.
 */
import type { InspectTarget } from './inspect';
import type { OfficeDocument } from './office';

export interface ToolField {
  readonly name: string;
  readonly label: string;
  readonly kind: 'text' | 'textarea' | 'number' | 'file';
  readonly placeholder?: string;
  readonly defaultValue?: string;
  readonly help?: string;
}

export interface ToolFile {
  readonly name: string;
  readonly base64: string;
}

export interface ToolAction {
  readonly id: string;
  readonly label: string;
  readonly description: string;
  readonly functionId: string;
  readonly fields: readonly ToolField[];
  /** 실행 후 선택 갱신이 필요한지(슬라이드 추가·삭제 등). */
  readonly refreshStructure?: boolean;
  readonly build: (values: Readonly<Record<string, string>>, file: ToolFile | null, ref: string | null) => unknown;
}

export const EMU_PER_INCH = 914_400;

function num(values: Readonly<Record<string, string>>, key: string): number | undefined {
  const raw = values[key]?.trim();
  if (raw === undefined || raw === '') return undefined;
  const parsed = Number(raw);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function inchesToEmu(values: Readonly<Record<string, string>>, key: string): number | undefined {
  const value = num(values, key);
  return value === undefined ? undefined : Math.round(value * EMU_PER_INCH);
}

function text(values: Readonly<Record<string, string>>, key: string): string | undefined {
  const raw = values[key];
  return raw === undefined || raw === '' ? undefined : raw;
}

/** 선택 객체의 `pkref1:` 참조(있으면). */
export function refForTarget(doc: OfficeDocument, target: InspectTarget): string | null {
  if (target.format === 'pptx') {
    // 엔진 인벤토리의 로케이터는 1부터(position)이고, 화면 인덱스는 0부터다(F4).
    const slideIndex = doc.slides()[target.index]?.position ?? target.index + 1;
    if (target.kind === 'slide') {
      return doc.objects().find((object) => object.object.kind === 'slide' && Number(object.object.locator['slideIndex']) === slideIndex)?.ref ?? null;
    }
    if (target.kind === 'shape') {
      return (
        doc
          .objects()
          .find(
            (object) =>
              object.object.kind === 'shape' &&
              Number(object.object.locator['slideIndex']) === slideIndex &&
              String(object.object.locator['shapeId'] ?? object.object.objectId ?? '') === target.shapeId,
          )?.ref ?? null
      );
    }
  }
  return null;
}

/** 화면 슬라이드 인덱스(0부터)를 계약 함수가 받는 슬라이드 번호(1부터)로 바꾼다. */
export function slidePositionOf(doc: OfficeDocument, index: number): number {
  return doc.slides()[index]?.position ?? index + 1;
}

function pptxSlideTools(index: number): ToolAction[] {
  const slide = { slideIndex: index };
  return [
    {
      id: 'slide-add',
      label: '슬라이드 추가',
      description: '레이아웃 기반 빈 슬라이드를 추가한다(placeholder는 만들지 않음).',
      functionId: 'pptx.slide.add',
      fields: [
        { name: 'position', label: '위치(1부터)', kind: 'number', placeholder: '비우면 끝' },
        { name: 'title', label: '제목 상자 텍스트', kind: 'text', placeholder: '선택' },
      ],
      refreshStructure: true,
      build: (values) => ({
        ...(num(values, 'position') === undefined ? {} : { position: num(values, 'position') }),
        ...(text(values, 'title') === undefined ? {} : { title: text(values, 'title') }),
      }),
    },
    {
      id: 'slide-duplicate',
      label: '슬라이드 복제',
      description: '원본 바로 뒤에 복제한다(미디어·차트 파트는 공유).',
      functionId: 'pptx.slide.duplicate',
      fields: [{ name: 'position', label: '위치(1부터)', kind: 'number', placeholder: '비우면 원본 뒤' }],
      refreshStructure: true,
      build: (values) => ({
        slideIndex: index,
        ...(num(values, 'position') === undefined ? {} : { position: num(values, 'position') }),
      }),
    },
    {
      id: 'slide-delete',
      label: '슬라이드 삭제',
      description: '슬라이드·노트를 제거한다. 미디어/차트 파트는 자산으로 보존된다.',
      functionId: 'pptx.slide.delete',
      fields: [],
      refreshStructure: true,
      build: () => slide,
    },
    {
      id: 'slide-move',
      label: '슬라이드 이동',
      description: '슬라이드 순서를 바꾼다(파트 이름 불변).',
      functionId: 'pptx.slide.move',
      fields: [{ name: 'toIndex', label: '이동할 위치(1부터)', kind: 'number', defaultValue: '1' }],
      refreshStructure: true,
      build: (values) => ({ slideIndex: index, toIndex: num(values, 'toIndex') ?? 1 }),
    },
    {
      id: 'notes-text',
      label: '발표자 노트 쓰기',
      description: '노트 본문을 설정한다(노트가 없으면 만든다).',
      functionId: 'pptx.notes.setText',
      fields: [{ name: 'text', label: '노트 텍스트', kind: 'textarea' }],
      build: (values) => ({ slideIndex: index, text: values['text'] ?? '' }),
    },
    {
      id: 'notes-inspect',
      label: '발표자 노트 읽기',
      description: '노트 파트와 텍스트를 읽는다.',
      functionId: 'pptx.notes.inspect',
      fields: [],
      build: () => ({ slideIndex: index }),
    },
  ];
}

function pptxShapeTools(
  index: number,
  shapeId: string,
  shape: { table: { rows: number; cols: number } | null; elementKind: string } | undefined,
): ToolAction[] {
  const target = () => ({ slideIndex: index, shapeId });
  const tools: ToolAction[] = [
    {
      id: 'shape-geometry',
      label: '위치·크기 변경',
      description: '도형의 위치와 크기를 인치 단위로 바꾼다(내부는 EMU 정수).',
      functionId: 'pptx.shape.setGeometry',
      fields: [
        { name: 'x', label: 'X (인치)', kind: 'number' },
        { name: 'y', label: 'Y (인치)', kind: 'number' },
        { name: 'cx', label: '너비 (인치)', kind: 'number' },
        { name: 'cy', label: '높이 (인치)', kind: 'number' },
        { name: 'rotation', label: '회전(도)', kind: 'number' },
      ],
      build: (values, _file, ref) => ({
        ...(ref === null ? target() : { ref }),
        ...(inchesToEmu(values, 'x') === undefined ? {} : { x: inchesToEmu(values, 'x') }),
        ...(inchesToEmu(values, 'y') === undefined ? {} : { y: inchesToEmu(values, 'y') }),
        ...(inchesToEmu(values, 'cx') === undefined ? {} : { cx: inchesToEmu(values, 'cx') }),
        ...(inchesToEmu(values, 'cy') === undefined ? {} : { cy: inchesToEmu(values, 'cy') }),
        ...(num(values, 'rotation') === undefined ? {} : { rotation: num(values, 'rotation') }),
      }),
    },
    {
      id: 'shape-text',
      label: '도형 텍스트 교체',
      description: '도형 본문 텍스트를 바꾼다(문단은 줄바꿈으로 구분).',
      functionId: 'pptx.shape.setText',
      fields: [{ name: 'text', label: '텍스트', kind: 'textarea' }],
      build: (values, _file, ref) => ({
        ...(ref === null ? target() : { ref }),
        paragraphs: (values['text'] ?? '').split('\n').map((line) => ({ runs: [{ text: line }] })),
      }),
    },
    {
      id: 'shape-delete',
      label: '도형 삭제',
      description: '도형 요소를 제거한다(같은 슬라이드의 다른 도형은 보존).',
      functionId: 'pptx.shape.delete',
      fields: [],
      refreshStructure: true,
      build: (_values, _file, ref) => (ref === null ? target() : { ref }),
    },
  ];

  if (shape?.table != null) {
    tools.push(
      {
        id: 'table-cell',
        label: '표 셀 텍스트',
        description: '표 셀 텍스트를 바꾼다(1부터).',
        functionId: 'pptx.table.setCellText',
        fields: [
          { name: 'row', label: '행', kind: 'number', defaultValue: '1' },
          { name: 'col', label: '열', kind: 'number', defaultValue: '1' },
          { name: 'text', label: '텍스트', kind: 'text' },
        ],
        build: (values, _file, ref) => ({
          ...(ref === null ? target() : { ref }),
          row: (num(values, 'row') ?? 1) - 1,
          col: (num(values, 'col') ?? 1) - 1,
          text: values['text'] ?? '',
        }),
      },
      {
        id: 'table-insert-row',
        label: '표 행 삽입',
        description: '템플릿 행 구조를 복제해 행을 넣는다.',
        functionId: 'pptx.table.insertRow',
        fields: [{ name: 'at', label: '위치', kind: 'number', placeholder: '비우면 끝' }],
        build: (values, _file, ref) => ({
          ...(ref === null ? target() : { ref }),
          ...(num(values, 'at') === undefined ? {} : { at: num(values, 'at') }),
        }),
      },
      {
        id: 'table-delete-row',
        label: '표 행 삭제',
        description: '지정한 행을 지운다(1부터).',
        functionId: 'pptx.table.deleteRow',
        fields: [{ name: 'row', label: '행', kind: 'number', defaultValue: '1' }],
        build: (values, _file, ref) => ({
          ...(ref === null ? target() : { ref }),
          row: (num(values, 'row') ?? 1) - 1,
        }),
      },
    );
  }

  if (shape?.elementKind === 'picture') {
    tools.push(
      {
        id: 'image-alt',
        label: '그림 대체 텍스트',
        description: '접근성 설명(p:cNvPr@descr)을 설정한다.',
        functionId: 'pptx.image.setAltText',
        fields: [{ name: 'description', label: '설명', kind: 'text' }],
        build: (values, _file, ref) => ({
          ...(ref === null ? target() : { ref }),
          description: values['description'] ?? '',
        }),
      },
      {
        id: 'image-replace',
        label: '그림 교체',
        description: '같은 포맷(PNG/JPEG/GIF/WebP/BMP)만 허용한다.',
        functionId: 'pptx.image.replace',
        fields: [{ name: 'file', label: '이미지 파일', kind: 'file' }],
        build: (_values, file, ref) => {
          if (file === null) throw new Error('이미지 파일을 선택하세요.');
          return { ...(ref === null ? target() : { ref }), dataBase64: file.base64 };
        },
      },
    );
  }
  return tools;
}

function docxPartTools(partName: string): ToolAction[] {
  return [
    {
      id: 'paragraph-list',
      label: '문단 목록',
      description: '본문 직계 문단의 텍스트·스타일·섹션 나누기를 읽는다.',
      functionId: 'docx.paragraph.list',
      fields: [{ name: 'limit', label: '최대 개수', kind: 'number', placeholder: '전체' }],
      build: (values) => ({
        ...(partName === '' ? {} : { partName }),
        ...(num(values, 'limit') === undefined ? {} : { limit: num(values, 'limit') }),
      }),
    },
    {
      id: 'paragraph-insert',
      label: '문단 삽입',
      description: '본문에 문단을 넣는다(스타일 id 선택).',
      functionId: 'docx.paragraph.insert',
      fields: [
        { name: 'text', label: '텍스트', kind: 'textarea' },
        { name: 'index', label: '위치(0부터)', kind: 'number', placeholder: '비우면 끝' },
        { name: 'style', label: '스타일 id', kind: 'text', placeholder: '예: Heading1' },
      ],
      refreshStructure: true,
      build: (values) => ({
        text: values['text'] ?? '',
        ...(num(values, 'index') === undefined ? {} : { index: num(values, 'index') }),
        ...(text(values, 'style') === undefined ? {} : { style: text(values, 'style') }),
      }),
    },
    {
      id: 'section-inspect',
      label: '섹션·페이지 설정 읽기',
      description: '페이지 크기·여백·머리글/바닥글 참조를 읽는다.',
      functionId: 'docx.section.inspect',
      fields: [],
      build: () => (partName === '' ? {} : { partName }),
    },
    {
      id: 'section-page',
      label: '페이지 설정',
      description: '방향·크기·여백(twips)을 바꾼다.',
      functionId: 'docx.section.setPage',
      fields: [
        { name: 'orientation', label: '방향', kind: 'text', placeholder: 'portrait | landscape' },
        { name: 'width', label: '너비(twips)', kind: 'number' },
        { name: 'height', label: '높이(twips)', kind: 'number' },
        { name: 'margin', label: '여백(twips, 전체)', kind: 'number' },
      ],
      build: (values) => ({
        ...(text(values, 'orientation') === undefined ? {} : { orientation: text(values, 'orientation') }),
        ...(num(values, 'width') === undefined ? {} : { width: num(values, 'width') }),
        ...(num(values, 'height') === undefined ? {} : { height: num(values, 'height') }),
        ...(num(values, 'margin') === undefined
          ? {}
          : { margins: { top: num(values, 'margin'), bottom: num(values, 'margin'), left: num(values, 'margin'), right: num(values, 'margin') } }),
      }),
    },
    {
      id: 'headerfooter-inspect',
      label: '머리글/바닥글 읽기',
      description: '섹션 참조 기반 머리글·바닥글 파트와 텍스트를 읽는다.',
      functionId: 'docx.headerFooter.inspect',
      fields: [],
      build: () => ({}),
    },
    {
      id: 'image-inspect',
      label: '그림 목록',
      description: 'word/media 파트와 사용처를 읽는다.',
      functionId: 'docx.image.inspect',
      fields: [],
      build: () => ({}),
    },
  ];
}

function docxParagraphTools(index: number): ToolAction[] {
  return [
    {
      id: 'paragraph-text',
      label: '문단 텍스트 교체',
      description: '첫 런의 서식을 유지하며 문단 전체 텍스트를 바꾼다.',
      functionId: 'docx.paragraph.setText',
      fields: [{ name: 'text', label: '텍스트', kind: 'textarea' }],
      build: (values) => ({ index, text: values['text'] ?? '' }),
    },
    {
      id: 'paragraph-insert-after',
      label: '이 문단 뒤에 삽입',
      description: '지정 문단 뒤에 새 문단을 넣는다.',
      functionId: 'docx.paragraph.insert',
      fields: [{ name: 'text', label: '텍스트', kind: 'textarea' }],
      refreshStructure: true,
      build: (values) => ({ index: index + 1, text: values['text'] ?? '' }),
    },
    {
      id: 'paragraph-delete',
      label: '문단 삭제',
      description: '섹션 나누기·rich content 문단은 거부된다.',
      functionId: 'docx.paragraph.delete',
      fields: [],
      refreshStructure: true,
      build: () => ({ index }),
    },
  ];
}

function docxImageTools(partName: string): ToolAction[] {
  return [
    {
      id: 'image-replace',
      label: '그림 교체',
      description: '같은 포맷의 이미지 바이트로 교체한다.',
      functionId: 'docx.image.replace',
      fields: [{ name: 'file', label: '이미지 파일', kind: 'file' }],
      build: (_values, file) => {
        if (file === null) throw new Error('이미지 파일을 선택하세요.');
        return { partName, dataBase64: file.base64 };
      },
    },
  ];
}

/** 선택 객체에서 쓸 수 있는 도구 목록. */
export function toolsFor(doc: OfficeDocument, target: InspectTarget | null): ToolAction[] {
  if (target === null) return [];
  if (target.format === 'pptx') {
    const slideIndex = slidePositionOf(doc, target.index);
    if (target.kind === 'slide') return pptxSlideTools(slideIndex);
    if (target.kind === 'shape') {
      const shape = doc.shapes(target.index).find((candidate) => candidate.shapeId === target.shapeId);
      return pptxShapeTools(slideIndex, target.shapeId, shape);
    }
    return [];
  }
  if (target.format === 'docx') {
    if (target.kind === 'part') return docxPartTools(target.partName);
    if (target.kind === 'paragraph') return docxParagraphTools(target.paragraph);
    if (target.kind === 'image') return docxImageTools(target.partName);
    if (target.kind === 'run') {
      return docxPartTools(target.partName).filter((tool) => tool.id === 'paragraph-list');
    }
  }
  return [];
}
