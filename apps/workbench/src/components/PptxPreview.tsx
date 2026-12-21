import { useCallback, useEffect, useRef, useState } from 'react';

import type { SlideItem, SlidePreview } from '../lib/preview';
import {
  MIN_SHAPE_INCH,
  PPTX_HANDLES,
  moveGeometry,
  pointerAngleDeg,
  resizeGeometry,
  rotationFromDrag,
} from '../lib/pptx-edit';
import type { PptxGeometry, PptxHandle } from '../lib/pptx-edit';
import { isEditableTarget } from '../lib/shortcuts';
import type { UiMode } from '../lib/ui-mode';
import { useImeGuard } from '../lib/use-ime-guard';

interface PptxPreviewProps {
  readonly preview: SlidePreview;
  readonly zoom: number;
  readonly selectedShapeId: string | null;
  readonly onSelectShape: (shapeId: string) => void;
  /** 일반 모드에서는 내부 도형 이름(`Rectangle 3 · shape`)을 화면에 드러내지 않는다(F3). */
  readonly mode?: UiMode;
  /** 엔진 주소(1부터) — `pptx.shape.*` 요청의 slideIndex. */
  readonly slidePosition?: number;
  /** 드래그 종료(pointerup) 커밋 — 성공 여부. 실패하면 화면은 엔진 상태로 되돌아간다. */
  readonly onGeometryCommit?: (shapeId: string, geometry: PptxGeometry) => Promise<boolean>;
  readonly onDeleteShape?: (shapeId: string) => void;
  readonly onDuplicateShape?: (shapeId: string) => void;
  readonly onZOrder?: (shapeId: string, order: 'front' | 'back' | 'forward' | 'backward') => void;
  /** 인라인 텍스트 편집 커밋 — 엔진 반영 성공 여부. */
  readonly onTextCommit?: (item: SlideItem, text: string) => Promise<boolean>;
  /** 편집 세션 경계 — 다음 편집의 Undo 병합 체인을 끊는다(D-7). */
  readonly onBoundary?: () => void;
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
  onGeometryCommit,
  onDeleteShape,
  onDuplicateShape,
  onZOrder,
  onTextCommit,
  onBoundary,
}: PptxPreviewProps): React.JSX.Element {
  const scale = zoom / 100;
  const width = Math.round(960 * scale);
  const height = Math.round((960 * preview.heightIn) / preview.widthIn * scale);
  const developer = mode === 'developer';
  const pxPerInX = width / preview.widthIn;
  const pxPerInY = height / preview.heightIn;

  const [draft, setDraft] = useState<{ shapeId: string; geometry: PptxGeometry } | null>(null);
  const [editing, setEditing] = useState<{ shapeId: string; value: string } | null>(null);
  const dragRef = useRef<DragSession | null>(null);
  const lastGeometryRef = useRef<PptxGeometry | null>(null);
  const editorRef = useRef<HTMLTextAreaElement | null>(null);
  const ime = useImeGuard();

  // 선택이 바뀌면 다른 도형의 인라인 편집은 닫는다.
  useEffect(() => {
    setEditing((current) => (current !== null && current.shapeId === selectedShapeId ? current : null));
  }, [selectedShapeId]);

  useEffect(() => {
    if (editing !== null) editorRef.current?.focus();
  }, [editing?.shapeId]);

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
    if (event.button !== 0 || editing !== null) return;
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

  const startInlineEdit = (item: SlideItem): void => {
    if (!isTextEditable(item) || editing !== null) return;
    onBoundary?.();
    setEditing({ shapeId: item.shapeId, value: item.text });
  };

  const commitEditing = useCallback(async (): Promise<void> => {
    if (editing === null) return;
    const item = preview.items.find((candidate) => candidate.shapeId === editing.shapeId);
    const value = editing.value;
    setEditing(null);
    if (item === undefined || value === item.text) return;
    await onTextCommit?.(item, value);
  }, [editing, onTextCommit, preview.items]);

  // 선택 도형 키보드 조작 — 입력 포커스가 아닐 때만(Delete/Backspace·Ctrl+D·Ctrl+]·[).
  useEffect(() => {
    if (selectedShapeId === null) return;
    const onKeyDown = (event: KeyboardEvent): void => {
      if (editing !== null) return;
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
  }, [editing, onDeleteShape, onDuplicateShape, onZOrder, selectedShapeId]);

  const selectedItem = selectedShapeId === null ? null : preview.items.find((item) => item.shapeId === selectedShapeId) ?? null;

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
              data-rotation={geometry.rotation.toFixed(2)}
              aria-label={label}
              title={label}
            >
              {item.kind === 'table' && item.table !== undefined ? (
                <table className="slide__table">
                  <tbody>
                    {item.table.cells.map((row, rowIndex) => (
                      <tr key={rowIndex}>
                        {row.map((cell, column) => (
                          <td key={column}>{cell}</td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              ) : null}
              {item.kind === 'picture' ? <span className="slide__badge">그림 · 미리보기 미지원</span> : null}
              {item.kind === 'chart' ? <span className="slide__badge">차트 · 미리보기 미지원</span> : null}
              {item.kind === 'group' ? <span className="slide__badge">그룹 · 개별 배치 미지원</span> : null}
              {item.kind === 'connector' ? <span className="slide__connector" aria-hidden="true" /> : null}
              {item.text !== '' && item.kind !== 'table' && !editingThis ? (
                <span className="slide__text">{item.text}</span>
              ) : null}
              {editingThis ? (
                <textarea
                  ref={editorRef}
                  className="pptx-inline-editor"
                  data-testid="pptx-inline-editor"
                  aria-label="도형 텍스트 편집"
                  value={editing.value}
                  onPointerDown={(event) => event.stopPropagation()}
                  onClick={(event) => event.stopPropagation()}
                  onDoubleClick={(event) => event.stopPropagation()}
                  onChange={(event) => setEditing({ shapeId: item.shapeId, value: event.target.value })}
                  onCompositionStart={ime.onCompositionStart}
                  onCompositionEnd={ime.onCompositionEnd}
                  onBlur={() => {
                    if (!ime.canCommitOnBlur()) return;
                    void commitEditing();
                  }}
                  onKeyDown={(event) => {
                    // 조합 중 Enter/Escape/단축키는 IME에 양보한다(Q7).
                    // textarea는 양보만 하면 Enter가 줄바꿈을 넣으므로 조합 중 Enter의 기본 동작만 막는다.
                    if (ime.shouldIgnoreKey(event)) {
                      if (event.key === 'Enter') event.preventDefault();
                      return;
                    }
                    if (event.key === 'Escape') {
                      event.preventDefault();
                      setEditing(null);
                      return;
                    }
                    if (event.key === 'Enter' && !event.shiftKey) {
                      event.preventDefault();
                      void commitEditing();
                    }
                  }}
                />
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
        {preview.unsupported.length === 0
          ? ''
          : ` · 미지원: ${preview.unsupported.map((entry) => `${entry.label} ${entry.count}`).join(', ')}`}
      </p>
    </div>
  );
}

