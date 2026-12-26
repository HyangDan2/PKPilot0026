import { useCallback, useEffect, useRef, useState } from 'react';

import type { SlideItem, SlidePreview } from '../lib/preview';
import {
  MIN_SHAPE_INCH,
  PPTX_HANDLES,
  moveGeometry,
  paragraphsOf,
  pointerAngleDeg,
  resizeGeometry,
  rotationFromDrag,
} from '../lib/pptx-edit';
import type { PptxGeometry, PptxHandle, PptxMergeResult, PptxPasteResult, PptxSplitResult } from '../lib/pptx-edit';
import {
  pptxAlignmentCss,
  pptxRunVisual,
  pptxShapesById,
  runVisualCss,
  runVisualDataAttrs,
} from '../lib/render-inspect';
import type { PptxRenderInspectValue, PptxTextRun } from '../lib/render-inspect';
import { isEditableTarget } from '../lib/shortcuts';
import type { UiMode } from '../lib/ui-mode';
import { useImeGuard } from '../lib/use-ime-guard';
import { PptxPictureContent } from './ImageSlot';
import type { PptxPictureSlot } from './ImageSlot';

interface PptxPreviewProps {
  readonly preview: SlidePreview;
  readonly zoom: number;
  readonly selectedShapeId: string | null;
  readonly onSelectShape: (shapeId: string) => void;
  /** 일반 모드에서는 내부 도형 이름(`Rectangle 3 · shape`)을 화면에 드러내지 않는다(F3). */
  readonly mode?: UiMode;
  /** 엔진 주소(1부터) — `pptx.shape.*` 요청의 slideIndex. */
  readonly slidePosition?: number;
  /** R1.2 H-1 — `pptx.render.inspect` 응답(런 서식·그룹 좌표). 없으면 평문 폴백. */
  readonly render?: PptxRenderInspectValue | null;
  /** 드래그 종료(pointerup) 커밋 — 성공 여부. 실패하면 화면은 엔진 상태로 되돌아간다. */
  readonly onGeometryCommit?: (shapeId: string, geometry: PptxGeometry) => Promise<boolean>;
  readonly onDeleteShape?: (shapeId: string) => void;
  readonly onDuplicateShape?: (shapeId: string) => void;
  readonly onZOrder?: (shapeId: string, order: 'front' | 'back' | 'forward' | 'backward') => void;
  /** 문단 텍스트 커밋(blur) — 엔진 반영 성공 여부. */
  readonly onTextCommit?: (item: SlideItem, paragraphIndex: number, original: string, value: string) => Promise<boolean>;
  /** 표 셀 텍스트 커밋 — `pptx.table.setCellText` 경유. 성공 여부. */
  readonly onTableCellCommit?: (shapeId: string, row: number, col: number, value: string) => Promise<boolean>;
  /** Enter 문단 분할 — 캐럿 위치 기반 `pptx.paragraph.split` 경유(대기 편집이 있으면 한 트랜잭션). */
  readonly onSplit?: (
    item: SlideItem,
    paragraphIndex: number,
    original: string,
    value: string,
    offset: number,
  ) => Promise<PptxSplitResult>;
  /** 문단 선두 Backspace 병합 — `pptx.paragraph.merge` 경유(오른쪽 문단 index를 보낸다). */
  readonly onMerge?: (item: SlideItem, paragraphIndex: number, original: string, value: string) => Promise<PptxMergeResult>;
  /** 여러 줄 붙여넣기 — `pptx.text.edit` + `pptx.paragraph.split`×N을 한 트랜잭션으로 실행한다. */
  readonly onPasteLines?: (
    item: SlideItem,
    paragraphIndex: number,
    original: string,
    value: string,
    start: number,
    end: number,
    pastedText: string,
  ) => Promise<PptxPasteResult>;
  /** 편집 세션 경계 — 다음 편집의 Undo 병합 체인을 끊는다(D-7). */
  readonly onBoundary?: () => void;
  /** R1.3 — 툴바 '텍스트 편집' 요청. nonce가 바뀔 때마다 해당 도형의 첫 문단 편집을 연다. */
  readonly editRequest?: { readonly shapeId: string; readonly nonce: number } | null;
  /** R1.3 Final B — 그림 도형의 실제 미디어 슬롯(shapeId → blob URL/미지원 사유). */
  readonly pictures?: ReadonlyMap<string, PptxPictureSlot>;
}

interface PptxParagraphEditing {
  readonly shapeId: string;
  readonly paragraphIndex: number;
  readonly value: string;
  /** 편집 시작 시점 문단 평문 — 바뀌지 않았으면 blur·분할·병합에서 텍스트 op를 보내지 않는다. */
  readonly original: string;
  /** 분할·병합 뒤 캐럿 위치 — 새 문단은 0, 병합 뒤에는 왼쪽 문단 끝. */
  readonly caret?: number;
}

interface PptxTableCellEditing {
  readonly shapeId: string;
  readonly row: number;
  readonly col: number;
  readonly value: string;
  readonly original: string;
}

/** 일반 모드의 도형 종류 표기 — 사용자 말. 내부 `elementKind` 값은 쓰지 않는다. */
const FRIENDLY_KIND: Readonly<Record<string, string>> = {
  table: '표',
  picture: '그림',
  chart: '차트',
  group: '그룹',
  connector: '연결선',
  text: '텍스트',
  shape: '도형',
};

/** 텍스트 본문을 인라인 편집할 수 있는 도형 종류인가. */
function isTextEditable(item: SlideItem): boolean {
  return item.kind === 'text' || item.kind === 'shape';
}

interface DragSession {
  readonly kind: 'move' | 'resize' | 'rotate';
  readonly shapeId: string;
  readonly startGeometry: PptxGeometry;
  readonly startX: number;
  readonly startY: number;
  readonly handle?: PptxHandle;
  readonly centerX?: number;
  readonly centerY?: number;
  readonly startPointerAngle?: number;
  moved: boolean;
}

/**
 * PPTX 슬라이드 프리뷰 — B305 + R1.1 M-1/B1 직접 편집.
 *
 * 도형을 실제 슬라이드 좌표(EMU → 인치)로 배치한다. 표현할 수 없는 요소(그림 바이트,
 * 차트, SmartArt)는 **빈 칸으로 두지 않고** 이름표가 붙은 상자로 그려 "미지원"임을 밝힌다.
 *
 * R1.1 B1 직접 편집:
 *  - 클릭 선택 + 선택 프레임·8방향 리사이즈 핸들·회전 핸들
 *  - 포인터 드래그 이동/리사이즈/회전 — 드래그 중에는 로컬 미리보기만 바꾸고,
 *    `pointerup`에서 엔진 `pptx.shape.setGeometry`로 **한 번만** 커밋한다(프레임마다 Undo 없음)
 *  - Delete/Backspace 삭제, Ctrl+D 복제, Ctrl+]·[ z-order, 선택 도구 막대
 *  - 더블클릭(또는 선택 후 Enter) 인라인 텍스트 편집 → `pptx.text.edit` / `pptx.paragraph.*`
 *  - 인라인 편집 입력칸에 한글 IME 조합 가드(Q7) — 조합 중 Enter/Esc/단축키를 양보한다
 */
export function PptxPreview({
  preview,
  zoom,
  selectedShapeId,
  onSelectShape,
  mode = 'standard',
  slidePosition = 1,
  render = null,
  onGeometryCommit,
  onDeleteShape,
  onDuplicateShape,
  onZOrder,
  onTextCommit,
  onTableCellCommit,
  onSplit,
  onMerge,
  onPasteLines,
  onBoundary,
  editRequest = null,
  pictures,
}: PptxPreviewProps): React.JSX.Element {
  const scale = zoom / 100;
  const width = Math.round(960 * scale);
  const height = Math.round((960 * preview.heightIn) / preview.widthIn * scale);
  const developer = mode === 'developer';
  const pxPerInX = width / preview.widthIn;
  const pxPerInY = height / preview.heightIn;
  /** pt → 화면 px — 슬라이드 폭 기준(100%에서 13.33″ 슬라이드는 1pt=1px). */
  const pxPerPt = width / (preview.widthIn * 72);
  /** R1.2 H-1 — 엔진 inspect 응답에서 도형별 서식·해석 좌표를 찾는다. */
  const renderedShapes = pptxShapesById(render);

  const [draft, setDraft] = useState<{ shapeId: string; geometry: PptxGeometry } | null>(null);
  const [editing, setEditing] = useState<PptxParagraphEditing | null>(null);
  const [cellEditing, setCellEditing] = useState<PptxTableCellEditing | null>(null);
  const dragRef = useRef<DragSession | null>(null);
  const lastGeometryRef = useRef<PptxGeometry | null>(null);
  const editorRef = useRef<HTMLTextAreaElement | null>(null);
  const busyRef = useRef(false);
  const ime = useImeGuard();

  // 선택이 바뀌면 다른 도형의 인라인 편집은 닫는다.
  useEffect(() => {
    setEditing((current) => (current !== null && current.shapeId === selectedShapeId ? current : null));
    setCellEditing((current) => (current !== null && current.shapeId === selectedShapeId ? current : null));
  }, [selectedShapeId]);

  // 툴바 '텍스트 편집' 요청 — 해당 도형의 첫 문단 인라인 편집을 연다(요청 nonce 1회 소비).
  const handledEditNonce = useRef<number | null>(null);
  useEffect(() => {
    if (editRequest === null || handledEditNonce.current === editRequest.nonce) return;
    const item = preview.items.find((candidate) => candidate.shapeId === editRequest.shapeId);
    if (item === undefined) return;
    handledEditNonce.current = editRequest.nonce;
    onSelectShape(item.shapeId);
    if (!isTextEditable(item)) return;
    onBoundary?.();
    const paragraphs = item.paragraphCount > 0 ? paragraphsOf(item.text, item.paragraphCount) : [''];
    setEditing({ shapeId: item.shapeId, paragraphIndex: 0, value: paragraphs[0] ?? '', original: paragraphs[0] ?? '' });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editRequest]);

  // 편집 중인 문단으로 포커스를 옮기고, 분할·병합 뒤에는 정해진 캐럿 위치로 되돌린다.
  useEffect(() => {
    if (editing === null) return;
    const element = editorRef.current;
    if (element === null) return;
    element.focus();
    if (editing.caret !== undefined) element.setSelectionRange(editing.caret, editing.caret);
  }, [editing?.shapeId, editing?.paragraphIndex, editing?.caret]);

  const geometryOf = useCallback(
    (item: SlideItem): PptxGeometry =>
      draft !== null && draft.shapeId === item.shapeId
        ? draft.geometry
        : { x: item.x, y: item.y, width: item.width, height: item.height, rotation: item.rotation },
    [draft],
  );

  const installDragListeners = useCallback(
    () => {
      const onMove = (event: PointerEvent): void => {
        const active = dragRef.current;
        if (active === null) return;
        const dxPx = event.clientX - active.startX;
        const dyPx = event.clientY - active.startY;
        if (!active.moved && Math.hypot(dxPx, dyPx) < 3) return;
        active.moved = true;
        const dxIn = dxPx / pxPerInX;
        const dyIn = dyPx / pxPerInY;
        let next: PptxGeometry;
        if (active.kind === 'move') {
          next = moveGeometry(active.startGeometry, dxIn, dyIn, {
            widthIn: preview.widthIn,
            heightIn: preview.heightIn,
          });
        } else if (active.kind === 'resize') {
          next = resizeGeometry(active.startGeometry, active.handle ?? 'se', dxIn, dyIn);
          next = {
            ...next,
            width: Math.max(MIN_SHAPE_INCH, next.width),
            height: Math.max(MIN_SHAPE_INCH, next.height),
          };
        } else {
          const angle = pointerAngleDeg(active.centerX ?? 0, active.centerY ?? 0, event.clientX, event.clientY);
          next = {
            ...active.startGeometry,
            rotation: rotationFromDrag(
              active.startGeometry.rotation,
              active.startPointerAngle ?? 0,
              angle,
            ),
          };
        }
        lastGeometryRef.current = next;
        setDraft({ shapeId: active.shapeId, geometry: next });
      };
      const onUp = (): void => {
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
        window.removeEventListener('pointercancel', onUp);
        const active = dragRef.current;
        dragRef.current = null;
        if (active === null) return;
        if (!active.moved) {
          setDraft(null);
          return;
        }
        const finalGeometry = lastGeometryRef.current ?? active.startGeometry;
        void (async () => {
          await onGeometryCommit?.(active.shapeId, finalGeometry);
          setDraft(null);
        })();
      };
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
      window.addEventListener('pointercancel', onUp);
    },
    [onGeometryCommit, preview.heightIn, preview.widthIn, pxPerInX, pxPerInY],
  );

  const beginMove = (event: React.PointerEvent<HTMLElement>, item: SlideItem): void => {
    if (event.button !== 0 || editing !== null || cellEditing !== null) return;
    event.stopPropagation();
    onSelectShape(item.shapeId);
    const startGeometry = geometryOf(item);
    dragRef.current = {
      kind: 'move',
      shapeId: item.shapeId,
      startGeometry,
      startX: event.clientX,
      startY: event.clientY,
      moved: false,
    };
    lastGeometryRef.current = startGeometry;
    setDraft({ shapeId: item.shapeId, geometry: startGeometry });
    installDragListeners();
  };

  const beginResize = (event: React.PointerEvent<HTMLElement>, item: SlideItem, handle: PptxHandle): void => {
    if (event.button !== 0) return;
    event.stopPropagation();
    event.preventDefault();
    onSelectShape(item.shapeId);
    const startGeometry = geometryOf(item);
    dragRef.current = {
      kind: 'resize',
      shapeId: item.shapeId,
      startGeometry,
      startX: event.clientX,
      startY: event.clientY,
      handle,
      moved: false,
    };
    lastGeometryRef.current = startGeometry;
    setDraft({ shapeId: item.shapeId, geometry: startGeometry });
    installDragListeners();
  };

  const beginRotate = (event: React.PointerEvent<HTMLElement>, item: SlideItem): void => {
    if (event.button !== 0) return;
    event.stopPropagation();
    event.preventDefault();
    onSelectShape(item.shapeId);
    const startGeometry = geometryOf(item);
    const itemElement = (event.currentTarget as HTMLElement).closest('.slide__item') as HTMLElement | null;
    const rect = itemElement?.getBoundingClientRect();
    const centerX = rect === undefined ? event.clientX : rect.left + rect.width / 2;
    const centerY = rect === undefined ? event.clientY : rect.top + rect.height / 2;
    dragRef.current = {
      kind: 'rotate',
      shapeId: item.shapeId,
      startGeometry,
      startX: event.clientX,
      startY: event.clientY,
      centerX,
      centerY,
      startPointerAngle: pointerAngleDeg(centerX, centerY, event.clientX, event.clientY),
      moved: false,
    };
    lastGeometryRef.current = startGeometry;
    setDraft({ shapeId: item.shapeId, geometry: startGeometry });
    installDragListeners();
  };

  /** 도형의 문단 평문 목록 — 본문이 없는 도형(문단 0개)은 빈 문단 하나로 편집한다. */
  const paragraphsFor = (item: SlideItem): string[] =>
    item.paragraphCount > 0 ? paragraphsOf(item.text, item.paragraphCount) : [''];

  /** 지정한 문단 편집 시작 — 편집 세션 경계를 끊는다(D-7). */
  const beginParagraphEditing = (item: SlideItem, paragraphIndex: number): void => {
    if (!isTextEditable(item)) return;
    onBoundary?.();
    const paragraphs = paragraphsFor(item);
    const index = Math.min(Math.max(paragraphIndex, 0), Math.max(0, paragraphs.length - 1));
    const value = paragraphs[index] ?? '';
    setEditing({ shapeId: item.shapeId, paragraphIndex: index, value, original: value });
  };

  const startInlineEdit = (item: SlideItem): void => {
    if (!isTextEditable(item) || editing !== null) return;
    beginParagraphEditing(item, 0);
  };

  /** blur — 바뀐 문단 텍스트만 최소 변경 구간 `pptx.text.edit` 1회로 커밋한다. */
  const commitEditing = useCallback(async (): Promise<void> => {
    if (editing === null || busyRef.current) return;
    const item = preview.items.find((candidate) => candidate.shapeId === editing.shapeId);
    const { shapeId, paragraphIndex, value, original } = editing;
    if (item === undefined) {
      setEditing(null);
      return;
    }
    if (value === original) {
      setEditing(null);
      return;
    }
    busyRef.current = true;
    try {
      const ok = onTextCommit === undefined ? true : await onTextCommit(item, paragraphIndex, original, value);
      if (ok) {
        // 그 사이 다른 문단으로 편집이 옮겨 갔으면 건드리지 않는다.
        setEditing((current) =>
          current !== null && current.shapeId === shapeId && current.paragraphIndex === paragraphIndex && current.value === value
            ? null
            : current,
        );
      }
    } finally {
      busyRef.current = false;
    }
  }, [editing, onTextCommit, preview.items]);

  /**
   * Enter — 캐럿 위치에서 문단을 둘로 나눈다(`pptx.paragraph.split` 1회 + 대기 텍스트 편집은 한 트랜잭션).
   * 분할 뒤 편집기는 오른쪽(새) 문단으로 옮겨 가고 캐럿을 맨 앞에 둔다.
   */
  const handleSplit = useCallback(
    async (caret: number | null): Promise<void> => {
      if (editing === null || busyRef.current) return;
      const item = preview.items.find((candidate) => candidate.shapeId === editing.shapeId);
      if (item === undefined) return;
      const { shapeId, paragraphIndex, value, original } = editing;
      // 본문이 아예 없는 도형은 나눌 문단이 없다 — Enter는 첫 텍스트 커밋으로 동작한다.
      if (item.paragraphCount <= 0) {
        await commitEditing();
        return;
      }
      busyRef.current = true;
      try {
        const offset = Math.min(Math.max(caret ?? value.length, 0), value.length);
        const result = onSplit === undefined ? undefined : await onSplit(item, paragraphIndex, original, value, offset);
        if (result === undefined || !result.ok) return;
        const right = result.right ?? value.slice(offset);
        const insertedIndex = result.insertedIndex ?? paragraphIndex + 1;
        setEditing({ shapeId, paragraphIndex: insertedIndex, value: right, original: right, caret: 0 });
      } finally {
        busyRef.current = false;
      }
    },
    [commitEditing, editing, onSplit, preview.items],
  );

  /**
   * 문단 선두 Backspace — 앞 문단과 합친다(`pptx.paragraph.merge` 1회 + 대기 텍스트 편집은 한 트랜잭션).
   * 병합 뒤 편집기는 왼쪽 문단으로 옮겨 가고 캐럿을 원래 경계(왼쪽 문단 끝)에 둔다.
   */
  const handleMerge = useCallback(async (): Promise<void> => {
    if (editing === null || busyRef.current) return;
    const item = preview.items.find((candidate) => candidate.shapeId === editing.shapeId);
    if (item === undefined) return;
    const { shapeId, paragraphIndex, value, original } = editing;
    if (paragraphIndex <= 0 || item.paragraphCount <= 1) return;
    busyRef.current = true;
    try {
      const leftText = paragraphsFor(item)[paragraphIndex - 1] ?? '';
      const result = onMerge === undefined ? undefined : await onMerge(item, paragraphIndex, original, value);
      if (result === undefined || !result.ok) return;
      const mergedText = result.mergedText ?? leftText + value;
      const mergedIndex = result.mergedIndex ?? paragraphIndex - 1;
      setEditing({ shapeId, paragraphIndex: mergedIndex, value: mergedText, original: mergedText, caret: leftText.length });
    } finally {
      busyRef.current = false;
    }
  }, [editing, onMerge, preview.items]);

  /**
   * 여러 줄 붙여넣기 — 줄바꿈을 문단 경계로 바꿔 `pptx.text.edit` + `pptx.paragraph.split`×N을
   * 한 트랜잭션으로 실행한다(복수 op이므로 실행기가 한 동작 = Undo 1단계로 묶는다).
   * 편집기는 마지막 줄 문단으로 옮겨 가고 캐럿을 붙여넣은 텍스트 끝에 둔다.
   */
  const handleMultilinePaste = useCallback(
    async (pastedText: string, start: number, end: number): Promise<void> => {
      if (editing === null || busyRef.current) return;
      const item = preview.items.find((candidate) => candidate.shapeId === editing.shapeId);
      if (item === undefined || onPasteLines === undefined) return;
      const { shapeId, paragraphIndex, value, original } = editing;
      busyRef.current = true;
      try {
        const result = await onPasteLines(item, paragraphIndex, original, value, start, end, pastedText);
        if (!result.ok || result.paragraphIndex === undefined || result.value === undefined) return;
        const nextValue = result.value;
        const caret = result.caret ?? nextValue.length;
        setEditing({ shapeId, paragraphIndex: result.paragraphIndex, value: nextValue, original: nextValue, caret });
      } finally {
        busyRef.current = false;
      }
    },
    [editing, onPasteLines, preview.items],
  );

  /**
   * 편집 중 다른 문단을 두번 클릭하면 그 문단으로 편집기를 옮긴다.
   * 대기 편집이 있으면 먼저 최소 구간 `pptx.text.edit`로 커밋한 뒤 옮겨 간다(문단 이동에도 손실 없음).
   */
  const switchEditingParagraph = useCallback(
    async (item: SlideItem, paragraphIndex: number): Promise<void> => {
      if (editing === null || busyRef.current) return;
      if (editing.shapeId !== item.shapeId || editing.paragraphIndex === paragraphIndex) return;
      busyRef.current = true;
      try {
        const { shapeId, paragraphIndex: currentIndex, value, original } = editing;
        if (value !== original) {
          const ok = onTextCommit === undefined ? true : await onTextCommit(item, currentIndex, original, value);
          if (!ok) return;
        }
        const paragraphs = paragraphsFor(item);
        const index = Math.min(Math.max(paragraphIndex, 0), Math.max(0, paragraphs.length - 1));
        const next = paragraphs[index] ?? '';
        setEditing({ shapeId, paragraphIndex: index, value: next, original: next, caret: next.length });
      } finally {
        busyRef.current = false;
      }
    },
    [editing, onTextCommit],
  );

  const commitCellEditing = useCallback(async (): Promise<void> => {
    if (cellEditing === null || busyRef.current) return;
    const { shapeId, row, col, value, original } = cellEditing;
    if (value === original) {
      setCellEditing(null);
      return;
    }
    if (onTableCellCommit === undefined) {
      setCellEditing(null);
      return;
    }
    busyRef.current = true;
    try {
      const ok = await onTableCellCommit(shapeId, row, col, value);
      if (ok) {
        setCellEditing((current) =>
          current !== null && current.shapeId === shapeId && current.row === row && current.col === col && current.value === value
            ? null
            : current,
        );
      }
    } finally {
      busyRef.current = false;
    }
  }, [cellEditing, onTableCellCommit]);

  // 선택 도형 키보드 조작 — 입력 포커스가 아닐 때만(Delete/Backspace·Ctrl+D·Ctrl+]·[).
  useEffect(() => {
    if (selectedShapeId === null) return;
    const onKeyDown = (event: KeyboardEvent): void => {
      if (editing !== null || cellEditing !== null) return;
      if (event.defaultPrevented) return;
      if (isEditableTarget(event.target)) return;
      if (event.key === 'Delete' || event.key === 'Backspace') {
        event.preventDefault();
        onDeleteShape?.(selectedShapeId);
        return;
      }
      const mod = event.ctrlKey || event.metaKey;
      if (!mod) return;
      const key = event.key.toLowerCase();
      if (key === 'd') {
        event.preventDefault();
        onDuplicateShape?.(selectedShapeId);
        return;
      }
      if (event.key === ']' || event.key === '}') {
        event.preventDefault();
        onZOrder?.(selectedShapeId, event.shiftKey ? 'front' : 'forward');
        return;
      }
      if (event.key === '[' || event.key === '{') {
        event.preventDefault();
        onZOrder?.(selectedShapeId, event.shiftKey ? 'back' : 'backward');
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [cellEditing, editing, onDeleteShape, onDuplicateShape, onZOrder, selectedShapeId]);

  const selectedItem = selectedShapeId === null ? null : preview.items.find((item) => item.shapeId === selectedShapeId) ?? null;
  /** 실렌더된 그림은 미지원 집계에서 뺀다 — 남은 항목만 명시한다. */
  const readyPictureCount = preview.items.filter((item) => item.kind === 'picture' && pictures?.get(item.shapeId)?.status === 'ready').length;
  const unsupportedSummary = preview.unsupported
    .map((entry) =>
      entry.label === '그림 이미지' ? { label: entry.label, count: Math.max(0, entry.count - readyPictureCount) } : entry,
    )
    .filter((entry) => entry.count > 0);

  return (
    <div className="slide-stage" data-testid="pptx-preview">
      <div
        className="slide"
        style={{ width: `${width}px`, height: `${height}px` }}
        data-slide-width={preview.widthIn.toFixed(2)}
        data-slide-height={preview.heightIn.toFixed(2)}
        data-slide-position={slidePosition}
      >
        {preview.items.length === 0 ? <p className="slide__empty">이 슬라이드에 배치할 수 있는 도형이 없습니다.</p> : null}
        {preview.items.map((item, index) => {
          const geometry = geometryOf(item);
          const style: React.CSSProperties = {
            left: `${(geometry.x / preview.widthIn) * 100}%`,
            top: `${(geometry.y / preview.heightIn) * 100}%`,
            width: `${Math.max((geometry.width / preview.widthIn) * 100, 0.6)}%`,
            height: `${Math.max((geometry.height / preview.heightIn) * 100, 0.6)}%`,
            ...(geometry.rotation === 0 ? {} : { transform: `rotate(${geometry.rotation}deg)` }),
          };
          const selected = item.shapeId === selectedShapeId;
          const className = `slide__item slide__item--${item.kind}${selected ? ' slide__item--selected' : ''}`;
          const friendly = FRIENDLY_KIND[item.kind] ?? '요소';
          // 일반 모드: "도형 3" 수준의 사용자 말. 개발자 모드: 엔진 이름·종류 그대로.
          const label = developer ? `${item.name ?? item.shapeId} · ${item.kind}` : `${friendly} ${index + 1}`;
          const editingThis = editing !== null && editing.shapeId === item.shapeId;
          const renderedShape = renderedShapes.get(item.shapeId);
          const resolvedGeometry = renderedShape?.transform?.resolved ?? null;
          const renderedParagraphs = renderedShape?.text?.paragraphs;
          const paragraphViews: readonly { readonly text: string; readonly runs: readonly PptxTextRun[]; readonly alignment: string | null }[] =
            renderedParagraphs !== undefined && renderedParagraphs.length > 0
              ? renderedParagraphs.map((paragraph) => ({
                  text: paragraph.text,
                  runs: paragraph.runs,
                  alignment: paragraph.alignment,
                }))
              : paragraphsFor(item).map((text) => ({ text, runs: [], alignment: null }));
          return (
            <div
              key={item.shapeId}
              role="button"
              tabIndex={0}
              className={className}
              style={style}
              onPointerDown={(event) => beginMove(event, item)}
              onDoubleClick={(event) => {
                event.stopPropagation();
                startInlineEdit(item);
              }}
              onKeyDown={(event) => {
                if (event.key === 'Enter' && !editingThis) {
                  event.preventDefault();
                  onSelectShape(item.shapeId);
                  startInlineEdit(item);
                }
              }}
              data-testid={`slide-item-${item.shapeId}`}
              data-kind={item.kind}
              data-editing={editingThis ? 'true' : undefined}
              data-rotation={geometry.rotation.toFixed(2)}
              data-depth={renderedShape === undefined ? undefined : renderedShape.depth}
              data-group-child={renderedShape !== undefined && renderedShape.depth > 0 ? 'true' : undefined}
              data-resolved-geometry={resolvedGeometry !== null ? 'true' : undefined}
              aria-label={label}
              title={label}
            >
              {item.kind === 'table' && item.table !== undefined ? (
                <table className="slide__table">
                  <tbody>
                    {item.table.cells.map((row, rowIndex) => (
                      <tr key={rowIndex}>
                        {row.map((cell, column) => {
                          const editingThisCell =
                            cellEditing !== null &&
                            cellEditing.shapeId === item.shapeId &&
                            cellEditing.row === rowIndex &&
                            cellEditing.col === column;
                          return (
                            <td
                              key={column}
                              data-row={rowIndex}
                              data-col={column}
                              data-editing={editingThisCell ? 'true' : undefined}
                              onDoubleClick={(event) => {
                                event.stopPropagation();
                                onSelectShape(item.shapeId);
                                onBoundary?.();
                                setEditing(null);
                                setCellEditing({
                                  shapeId: item.shapeId,
                                  row: rowIndex,
                                  col: column,
                                  value: cell,
                                  original: cell,
                                });
                              }}
                            >
                              {editingThisCell && cellEditing !== null ? (
                                <textarea
                                  className="pptx-inline-editor"
                                  data-testid="pptx-table-cell-editor"
                                  aria-label={`표 ${rowIndex + 1}행 ${column + 1}열 편집`}
                                  autoFocus
                                  rows={Math.max(1, cellEditing.value.split('\n').length)}
                                  value={cellEditing.value}
                                  onPointerDown={(event) => event.stopPropagation()}
                                  onClick={(event) => event.stopPropagation()}
                                  onDoubleClick={(event) => event.stopPropagation()}
                                  onChange={(event) => {
                                    const nextValue = event.target.value;
                                    setCellEditing((current) =>
                                      current === null || current.shapeId !== item.shapeId ? current : { ...current, value: nextValue },
                                    );
                                  }}
                                  onCompositionStart={ime.onCompositionStart}
                                  onCompositionEnd={ime.onCompositionEnd}
                                  onBlur={() => {
                                    if (!ime.canCommitOnBlur()) return;
                                    void commitCellEditing();
                                  }}
                                  onKeyDown={(event) => {
                                    if (ime.shouldIgnoreKey(event)) {
                                      if (event.key === 'Enter') event.preventDefault();
                                      return;
                                    }
                                    if (event.key === 'Escape') {
                                      event.preventDefault();
                                      setCellEditing(null);
                                      return;
                                    }
                                    if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
                                      event.preventDefault();
                                      void commitCellEditing();
                                    }
                                  }}
                                />
                              ) : (
                                cell
                              )}
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              ) : null}
              {item.kind === 'picture' ? (
                <PptxPictureContent
                  slot={pictures?.get(item.shapeId)}
                  flipH={renderedShape?.transform?.resolved?.flipH === true}
                  flipV={renderedShape?.transform?.resolved?.flipV === true}
                  shapeId={item.shapeId}
                />
              ) : null}
              {item.kind === 'chart' ? <span className="slide__badge">차트 · 미리보기 미지원</span> : null}
              {item.kind === 'group' ? (
                <span className="slide__badge" data-testid={`pptx-group-badge-${item.shapeId}`}>
                  {resolvedGeometry !== null ? '그룹' : '그룹 · 개별 배치 미지원'}
                </span>
              ) : null}
              {item.kind === 'connector' ? <span className="slide__connector" aria-hidden="true" /> : null}
              {item.kind !== 'table' && (item.text !== '' || editingThis) ? (
                <div
                  className={`slide__text${editingThis ? ' slide__text--editing' : ''}`}
                  data-editing-paragraph={editingThis && editing !== null ? editing.paragraphIndex : undefined}
                >
                  {paragraphViews.map((paragraph, paragraphIndex) => {
                    const paragraphText = paragraph.text;
                    const editingThisParagraph = editingThis && editing !== null && editing.paragraphIndex === paragraphIndex;
                    if (editingThisParagraph && editing !== null) {
                      return (
                        <textarea
                          key={`editor-${paragraphIndex}`}
                          ref={editorRef}
                          className="pptx-inline-editor"
                          data-testid="pptx-inline-editor"
                          aria-label={`문단 ${paragraphIndex + 1} 편집`}
                          rows={1}
                          value={editing.value}
                          onPointerDown={(event) => event.stopPropagation()}
                          onClick={(event) => event.stopPropagation()}
                          onDoubleClick={(event) => event.stopPropagation()}
                          onChange={(event) => {
                            const nextValue = event.target.value;
                            setEditing((current) =>
                              current === null || current.shapeId !== item.shapeId ? current : { ...current, value: nextValue },
                            );
                          }}
                          onCompositionStart={ime.onCompositionStart}
                          onCompositionEnd={ime.onCompositionEnd}
                          onBlur={() => {
                            if (!ime.canCommitOnBlur()) return;
                            void commitEditing();
                          }}
                          onPaste={(event) => {
                            const text = event.clipboardData.getData('text/plain');
                            if (!/\r|\n/.test(text)) return; // 한 줄 붙여넣기는 기본 동작(보통 텍스트 편집)
                            event.preventDefault();
                            const element = event.currentTarget;
                            void handleMultilinePaste(text, element.selectionStart, element.selectionEnd);
                          }}
                          onKeyDown={(event) => {
                            // 조합 중 Enter/Backspace/Escape/단축키는 IME에 양보한다(Q7).
                            // textarea는 양보만 하면 Enter가 줄바꿈을 넣으므로 조합 중 Enter의 기본 동작만 막는다.
                            if (ime.shouldIgnoreKey(event)) {
                              if (event.key === 'Enter') event.preventDefault();
                              return;
                            }
                            const element = event.currentTarget;
                            if (event.key === 'Escape') {
                              event.preventDefault();
                              setEditing(null);
                              return;
                            }
                            if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
                              event.preventDefault();
                              void commitEditing();
                              return;
                            }
                            if (event.key === 'Enter') {
                              event.preventDefault();
                              void handleSplit(element.selectionStart);
                              return;
                            }
                            if (
                              event.key === 'Backspace' &&
                              element.selectionStart === 0 &&
                              element.selectionEnd === 0 &&
                              editing.paragraphIndex > 0
                            ) {
                              event.preventDefault();
                              void handleMerge();
                            }
                          }}
                        />
                      );
                    }
                    if (!isTextEditable(item)) {
                      return paragraphText === '' ? null : (
                        <span key={`p-${paragraphIndex}`} className="slide__text-paragraph">
                          {paragraphText}
                        </span>
                      );
                    }
                    const alignment = pptxAlignmentCss(paragraph.alignment);
                    return (
                      <span
                        key={`p-${paragraphIndex}`}
                        className="slide__text-paragraph"
                        data-testid={`pptx-paragraph-${paragraphIndex}`}
                        data-alignment={paragraph.alignment ?? undefined}
                        style={alignment === null ? undefined : { textAlign: alignment }}
                        title={`문단 ${paragraphIndex + 1}`}
                        onMouseDown={editingThis ? (event) => event.preventDefault() : undefined}
                        onDoubleClick={(event) => {
                          event.stopPropagation();
                          if (editingThis) {
                            void switchEditingParagraph(item, paragraphIndex);
                          } else {
                            beginParagraphEditing(item, paragraphIndex);
                          }
                        }}
                      >
                        {paragraphText === '' && editingThis ? (
                          '\u00a0'
                        ) : paragraph.runs.length > 0 ? (
                          // R1.2 H-1 — 엔진 `pptx.render.inspect`의 문단 런(서식 포함). 런 경계는 B-2 미리보기 모델과 같다.
                          paragraph.runs.map((run, runIndex) => {
                            const visual = pptxRunVisual(run.format, run.hyperlink ?? null);
                            const css = runVisualCss(visual, visual.fontSizePt === null ? null : visual.fontSizePt * pxPerPt);
                            const linkTitle =
                              run.hyperlink === null || run.hyperlink === undefined
                                ? undefined
                                : (run.hyperlink.targetPartName ?? `하이퍼링크 (${run.hyperlink.relId})`);
                            return (
                              <span
                                key={`run-${runIndex}`}
                                className={`slide__run${visual.link ? ' slide__run--link' : ''}`}
                                data-testid="pptx-run"
                                data-run-index={runIndex}
                                {...runVisualDataAttrs(visual)}
                                style={css as React.CSSProperties}
                                title={linkTitle}
                              >
                                {run.text}
                              </span>
                            );
                          })
                        ) : (item.paragraphs?.[paragraphIndex]?.runs.length ?? 0) > 0 ? (
                          // R1.2 B-2 — inspect 응답이 없을 때도 엔진 런 경계(평문)를 span으로 보존한다.
                          (item.paragraphs?.[paragraphIndex]?.runs ?? []).map((run, runIndex) => (
                            <span
                              key={`run-${runIndex}`}
                              className="slide__run"
                              data-testid="pptx-run"
                              data-run-index={runIndex}
                            >
                              {run}
                            </span>
                          ))
                        ) : (
                          paragraphText
                        )}
                      </span>
                    );
                  })}
                </div>
              ) : null}
              {selected && !editingThis ? (
                <>
                  {PPTX_HANDLES.map((handle) => (
                    <span
                      key={handle}
                      className={`pptx-handle pptx-handle--${handle}`}
                      data-testid={`pptx-handle-${handle}`}
                      role="presentation"
                      onPointerDown={(event) => beginResize(event, item, handle)}
                    />
                  ))}
                  <span
                    className="pptx-rotate"
                    data-testid="pptx-rotate-handle"
                    role="presentation"
                    title="회전"
                    onPointerDown={(event) => beginRotate(event, item)}
                  />
                </>
              ) : null}
            </div>
          );
        })}
      </div>
      {selectedShapeId !== null && editing === null ? (
        <div className="pptx-toolbar" data-testid="pptx-shape-toolbar" role="toolbar" aria-label="선택한 도형 조작">
          {selectedItem === null ? null : (
            <span className="pptx-toolbar__title">
              {developer ? selectedItem.name ?? selectedItem.shapeId : FRIENDLY_KIND[selectedItem.kind] ?? '요소'}
            </span>
          )}
          <button type="button" className="btn btn--tiny" data-testid="pptx-shape-edit" onClick={() => selectedItem !== null && startInlineEdit(selectedItem)}>
            텍스트
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-shape-duplicate" onClick={() => onDuplicateShape?.(selectedShapeId)}>
            복제
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-z-front" onClick={() => onZOrder?.(selectedShapeId, 'front')}>
            맨 앞으로
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-z-forward" onClick={() => onZOrder?.(selectedShapeId, 'forward')}>
            앞으로
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-z-backward" onClick={() => onZOrder?.(selectedShapeId, 'backward')}>
            뒤로
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-z-back" onClick={() => onZOrder?.(selectedShapeId, 'back')}>
            맨 뒤로
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-shape-delete" onClick={() => onDeleteShape?.(selectedShapeId)}>
            삭제
          </button>
        </div>
      ) : null}
      <p className="preview__note" data-testid="pptx-preview-note">
        {preview.items.length}개 요소 배치 · {preview.widthIn.toFixed(2)}″ × {preview.heightIn.toFixed(2)}″
        {preview.withoutGeometry === 0 ? '' : ` · 위치 미지정 ${preview.withoutGeometry}개(보존)`}
        {unsupportedSummary.length === 0
          ? ''
          : ` · 미지원: ${unsupportedSummary.map((entry) => `${entry.label} ${entry.count}`).join(', ')}`}
      </p>
    </div>
  );
}

