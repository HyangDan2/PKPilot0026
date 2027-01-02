import { Suspense, lazy, useCallback, useEffect, useMemo, useRef, useState } from 'react';

import { docxMergeOp, docxSplitOp, docxTextCommitOp } from '../lib/docx-edit';
import { isTauriDesktop } from '../lib/external-office-bridge';
import { fitScale } from '../lib/fit';
import { friendlyGroupLabel } from '../lib/outline';
import type { OfficeRunView } from '../lib/office';
import type { RunOfficeOps } from '../lib/office-edit';
import { buildDocxPreview, buildSlidePreview } from '../lib/preview';
import type { DocxPageMetrics } from '../lib/docx-pages';
import { buildSlidePreviewWithRender } from '../lib/preview-render';
import type { SlideItem } from '../lib/preview';
import {
  deleteOp,
  duplicateOp,
  geometryOp,
  pptxMergeOp,
  pptxMultilinePasteOps,
  pptxSetShapeTextOp,
  pptxSplitOp,
  pptxTextCommitOp,
  zOrderOp,
} from '../lib/pptx-edit';
import type { PptxGeometry, PptxMergeResult, PptxOp, PptxPasteResult, PptxSplitResult } from '../lib/pptx-edit';
import { inspectDocxRender, inspectPptxRender, pptxShapesById } from '../lib/render-inspect';
import type { DocxRenderInspectValue, PptxRenderInspectValue } from '../lib/render-inspect';
import { inspectUnsupportedLabel, loadMediaParts, mediaFailureLabel } from '../lib/media-slot';
import type { LoadedMedia, MediaFailureReason } from '../lib/media-slot';
import type { PptxPictureSlot } from './ImageSlot';
import type { UiMode } from '../lib/ui-mode';
import { useImeGuard } from '../lib/use-ime-guard';
import { DocxPreview } from './DocxPreview';
import type { DocxBlockClick, DocxMergeResult, DocxSplitResult } from './DocxPreview';
import { ExternalOfficeBar } from './ExternalOfficeBar';
import { PptxPreview } from './PptxPreview';

const PlanBDocxViewer = lazy(() => import('./PlanBDocxViewer'));
const PlanBPptxViewer = lazy(() => import('./PlanBPptxViewer'));
const ServerRenderViewer = lazy(() => import('./ServerRenderViewer'));

export type OfficeViewMode = 'edit' | 'hq';

interface OfficeDocumentViewProps {
  readonly doc: import('../lib/office').OfficeDocument;
  readonly groupIndex: number;
  readonly onSelectGroup: (index: number) => void;
  readonly onEditRun: (run: OfficeRunView, text: string) => Promise<string | null>;
  readonly sourceBytes: number;
  readonly dirty: boolean;
  readonly selectedRunKey: string | null;
  readonly zoom: number;
  /** 화면 맞춤 — 스테이지 폭에 맞춰 줄인다(요구사항 5). */
  readonly fit: boolean;
  readonly mode: UiMode;
  readonly slideSize: { widthIn: number; heightIn: number };
  readonly selectedShapeId: string | null;
  readonly onSelectShape: (shapeId: string) => void;
  readonly dragging: boolean;
  readonly onDragOver: (event: React.DragEvent<HTMLElement>) => void;
  readonly onDragLeave: () => void;
  readonly onDrop: (event: React.DragEvent<HTMLElement>) => void;
  /** 아직 Enter/적용하지 않은 런 입력이 있는지 알린다 — Document Guard가 Dirty로 취급한다. */
  readonly onPendingDraftsChange?: (pending: boolean) => void;
  /** 저장 직전 호출 — 미적용 런 입력을 엔진에 반영한다(요구사항 6). 실패하면 false. */
  readonly flushDraftsRef?: React.MutableRefObject<(() => Promise<boolean>) | null>;
  /** R1.1 M-1 직접 편집 op 실행기 — App의 커널 `*.execute`·히스토리·알림·리프레시를 한 길로 태운다. */
  readonly onOfficeOps?: RunOfficeOps;
  /** 편집 세션 경계 — 다음 편집의 Undo 병합 체인을 끊는다(D-7). */
  readonly onOfficeBoundary?: () => void;
  /** R1.3 — DOCX 실제 페이지 크기·여백(`docx.section.inspect`). */
  readonly docxPage?: DocxPageMetrics;
  /** R1.3 — 선택한 DOCX 블록(문단/표) — 문단·표 도구와 속성 패널이 쓴다. */
  readonly selectedBlock?: DocxBlockClick | null;
  readonly onSelectBlock?: (block: DocxBlockClick) => void;
  /** R1.3 — 툴바 '텍스트 편집' 버튼이 선택 도형의 인라인 편집기를 연다(1회 소비). */
  readonly pptxEditRequest?: { readonly shapeId: string; readonly nonce: number } | null;
  /** Track 1 — 서버 아티팩트 세션에 동기화된 경우 고화질 LibreOffice 렌더 정보. */
  readonly serverRender?: { readonly sessionId: string; readonly artifactId: string } | null;
  /** Track 2 — 외부 오피스에서 수정된 파일 바이트를 워크벤치에 다시 반영한다. */
  readonly onReloadBytes?: (name: string, bytes: Uint8Array) => Promise<void>;
  /** 외부 오피스 / 뷰어 상태 알림. */
  readonly onNotice?: (notice: { readonly kind: 'ok' | 'error'; readonly text: string }) => void;
}

/** 슬라이드·페이지의 기준 폭(px, 100%). */
export const SLIDE_BASE_WIDTH = 960;
export const PAGE_BASE_WIDTH = 794;

/**
 * PPTX·DOCX 가운데 화면 — 구역 탭 + **실제 문서 프리뷰**(B305·B307) + 텍스트 편집.
 *
 * 일반 모드: 문서 이름·텍스트만. 개발자 모드: 파트/런 주소·documentId·리비전까지.
 * 캔버스는 "맞춤" 상태에서 스테이지 폭에 맞춰 줄어들어 390px에도 가로 스크롤이 없다.
 */
export function OfficeDocumentView({
  doc,
  groupIndex,
  onSelectGroup,
  onEditRun,
  sourceBytes,
  dirty,
  selectedRunKey,
  zoom,
  fit,
  mode,
  slideSize,
  selectedShapeId,
  onSelectShape,
  dragging,
  onDragOver,
  onDragLeave,
  onDrop,
  onPendingDraftsChange,
  flushDraftsRef,
  onOfficeOps,
  onOfficeBoundary,
  docxPage,
  selectedBlock = null,
  onSelectBlock,
  pptxEditRequest = null,
  serverRender = null,
  onReloadBytes,
  onNotice,
}: OfficeDocumentViewProps): React.JSX.Element {
  // 편집 후 엔진 상태가 바뀌므로 캐시하지 않는다(슬라이드 추가·삭제가 즉시 보여야 한다).
  const groups = doc.groups();
  const runs = doc.runs(groupIndex);
  const [drafts, setDrafts] = useState<Record<string, string>>({});
  const [applied, setApplied] = useState<Record<string, string>>({});
  const [errors, setErrors] = useState<Record<string, string>>({});
  const [busyKey, setBusyKey] = useState<string | null>(null);
  const [showRuns, setShowRuns] = useState(mode === 'developer');
  const [viewMode, setViewMode] = useState<OfficeViewMode>('edit');
  const [hqBytes, setHqBytes] = useState<Uint8Array | null>(null);
  const [hqBytesRev, setHqBytesRev] = useState<string>('');
  const desktop = isTauriDesktop();
  const stageRef = useRef<HTMLDivElement>(null);
  const [stageWidth, setStageWidth] = useState(0);
  const developer = mode === 'developer';
  /** 한글 IME 조합 중 Enter를 커밋으로 가로채지 않는다(R1.1 Q7·X3). */
  const ime = useImeGuard();

  // 리비전이 바뀌면 프리뷰 모델을 다시 만든다(편집 반영).
  const revision = doc.revision();

  // 고화질 뷰(Plan B)가 활성화되면 현재 리비전의 OOXML 바이트를 지연 추출한다.
  useEffect(() => {
    if (viewMode !== 'hq') return;
    const revKey = `${doc.identity.documentId}:${revision}`;
    if (hqBytes !== null && hqBytesRev === revKey) return;
    let cancelled = false;
    void doc
      .export()
      .then((exported) => {
        if (!cancelled) {
          setHqBytes(exported);
          setHqBytesRev(revKey);
        }
      })
      .catch(() => {
        if (!cancelled) {
          setHqBytes(null);
        }
      });
    return () => {
      cancelled = true;
    };
  }, [doc, revision, viewMode, hqBytes, hqBytesRev]);

  const exportDocBytes = useCallback(async (): Promise<Uint8Array | null> => {
    try {
      return await doc.export();
    } catch {
      return null;
    }
  }, [doc]);

  /* ── R1.2 H-1 — `pptx.render.inspect`·`docx.render.inspect`(Contract v1.2.0, 읽기 전용) ──
   * 런 서식(굵게·기울임·밑줄·색·글꼴 크기·하이퍼링크)과 그룹 좌표 변환 결과는 엔진 inspect가
   * 돌려주는 값만 쓴다(Workbench ZIP/XML 직접 읽기 0줄). 같은 리비전에서만 유효한 값으로
   * 태그해, 편집 직후 응답이 오기 전에는 이전 리비전의 서식이 새 텍스트에 섞이지 않게 한다.
   */
  const [renderInspect, setRenderInspect] = useState<
    | { readonly revision: string; readonly kind: 'pptx'; readonly value: PptxRenderInspectValue | null }
    | { readonly revision: string; readonly kind: 'docx'; readonly value: DocxRenderInspectValue | null }
    | null
  >(null);
  useEffect(() => {
    let cancelled = false;
    const groupEntry = doc.groups()[groupIndex];
    if (groupEntry === undefined) {
      setRenderInspect(null);
      return;
    }
    if (doc.kind === 'pptx') {
      void inspectPptxRender(doc, groupEntry.position).then((value) => {
        if (!cancelled) setRenderInspect({ revision, kind: 'pptx', value });
      });
    } else {
      void inspectDocxRender(doc, groupIndex === 0 ? undefined : groupEntry.partName).then((value) => {
        if (!cancelled) setRenderInspect({ revision, kind: 'docx', value });
      });
    }
    return () => {
      cancelled = true;
    };
  }, [doc, groupIndex, revision]);
  const pptxRender =
    renderInspect !== null && renderInspect.kind === 'pptx' && renderInspect.revision === revision
      ? renderInspect.value
      : null;
  const docxRender =
    renderInspect !== null && renderInspect.kind === 'docx' && renderInspect.revision === revision
      ? renderInspect.value
      : null;

  // 스테이지 폭 — "맞춤" 배율의 기준(창 폭·패널 접힘에 따라 바뀐다).
  useEffect(() => {
    const element = stageRef.current;
    if (element === null) return;
    const observer = new ResizeObserver((entries) => {
      const width = entries[0]?.contentRect.width ?? element.clientWidth;
      setStageWidth(Math.round(width));
    });
    observer.observe(element);
    setStageWidth(Math.round(element.clientWidth));
    return () => observer.disconnect();
  }, []);

  // 되돌리기·트랜잭션 취소처럼 **엔진 상태가 밖에서** 바뀌면 입력 초안을 버린다.
  useEffect(() => {
    setDrafts({});
    setApplied({});
    setErrors({});
  }, [revision]);
  const slidePreview = useMemo(
    () => (doc.kind === 'pptx' ? buildSlidePreviewWithRender(doc, groupIndex, slideSize, pptxRender) : null),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [doc, groupIndex, revision, slideSize.widthIn, slideSize.heightIn, pptxRender],
  );
  /** 슬라이드 썸네일 — 기존 미리보기 모델(읽기)만으로 축소 배치한다(엔진 쓰기 없음). */
  const slideThumbnails = useMemo(
    () =>
      doc.kind === 'pptx'
        ? groups.map((group) => ({ index: group.index, position: group.position, preview: buildSlidePreview(doc, group.index, slideSize) }))
        : [],
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [doc, groups.length, revision, slideSize.widthIn, slideSize.heightIn],
  );
  const docxPreview = useMemo(
    () => (doc.kind === 'docx' ? buildDocxPreview(doc, groupIndex) : null),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [doc, groupIndex, revision],
  );

  // R1.3 — DOCX 맞춤 기준은 실제 페이지 폭(`docx.section.inspect`의 w:pgSz ÷ 15). 가로 문서도 넘침 0.
  const baseWidth =
    doc.kind === 'pptx'
      ? SLIDE_BASE_WIDTH
      : docxPage !== undefined
        ? Math.max(1, Math.round(docxPage.widthTwips / 15))
        : PAGE_BASE_WIDTH;
  const effectiveZoom = fit ? Math.round(fitScale(stageWidth, baseWidth) * 100) : zoom;

  const apply = async (run: OfficeRunView): Promise<boolean> => {
    const next = drafts[run.key] ?? run.text;
    if (next === run.text) {
      setDrafts((current) => ({ ...current, [run.key]: run.text }));
      setErrors((current) => ({ ...current, [run.key]: '' }));
      return true;
    }
    setBusyKey(run.key);
    const error = await onEditRun(run, next);
    setBusyKey(null);
    if (error === null) {
      setApplied((current) => ({ ...current, [run.key]: next }));
      setDrafts((current) => ({ ...current, [run.key]: next }));
      setErrors((current) => ({ ...current, [run.key]: '' }));
      return true;
    }
    setErrors((current) => ({ ...current, [run.key]: error }));
    return false;
  };

  /**
   * 저장 직전 미적용 입력 flush — 앱이 `flushDraftsRef`로 부른다.
   * 입력칸에만 있던 텍스트를 엔진에 반영해 저장에서 빠지지 않게 한다.
   */
  const pendingRuns = runs.filter((run) => {
    const next = drafts[run.key];
    return next !== undefined && next !== run.text;
  });
  const hasPendingDrafts = pendingRuns.length > 0;

  useEffect(() => {
    onPendingDraftsChange?.(hasPendingDrafts);
  }, [hasPendingDrafts, onPendingDraftsChange]);

  useEffect(() => {
    if (flushDraftsRef === undefined) return;
    flushDraftsRef.current = async (): Promise<boolean> => {
      let ok = true;
      for (const run of pendingRuns) {
        if (!(await apply(run))) ok = false;
      }
      return ok;
    };
    return () => {
      flushDraftsRef.current = null;
    };
  });

  const group = groups.find((candidate) => candidate.index === groupIndex);
  const slidePosition = group?.position ?? groupIndex + 1;

  /* ── R1.3 FINAL B — 그림 실렌더링 미디어 로딩(A 엔진 readMediaPart · 읽기 전용) ─── */

  const [pptxPictures, setPptxPictures] = useState<ReadonlyMap<string, PptxPictureSlot>>(() => new Map());
  const [docxMedia, setDocxMedia] = useState<{ readonly media: ReadonlyMap<string, LoadedMedia>; readonly failures: ReadonlyMap<string, MediaFailureReason> }>(
    () => ({ media: new Map(), failures: new Map() }),
  );

  const pptxPictureShapes = useMemo(() => {
    if (doc.kind !== 'pptx' || pptxRender === null) return [];
    const rendered = pptxShapesById(pptxRender, slidePosition);
    const slides = pptxRender.slides.find((slide) => slide.slideIndex === slidePosition) ?? pptxRender.slides[0];
    if (slides === undefined) return [];
    return slides.shapes
      .filter((shape) => shape.picture !== null && shape.picture !== undefined && rendered.has(shape.shapeId))
      .map((shape) => ({
        shapeId: shape.shapeId,
        picture: shape.picture!,
        alt: shape.name ?? shape.shapeId,
      }));
  }, [doc.kind, pptxRender, slidePosition]);

  // PPTX — picture.renderable이면 targetPartName을 `readMediaPart`로 읽어 data URL 슬롯으로 만든다.
  useEffect(() => {
    if (doc.kind !== 'pptx' || pptxRender === null || pptxPictureShapes.length === 0) {
      setPptxPictures(new Map());
      return;
    }
    let cancelled = false;
    const requests = pptxPictureShapes
      .filter((shape) => shape.picture.renderable === true && shape.picture.targetPartName !== null)
      .map((shape) => ({
        partName: shape.picture.targetPartName as string,
        contentType: shape.picture.contentType,
        alt: shape.alt,
      }));
    void loadMediaParts(doc, requests)
      .then((result) => {
        if (cancelled) return;
        const next = new Map<string, PptxPictureSlot>();
        for (const shape of pptxPictureShapes) {
          const target = shape.picture.targetPartName;
          if (shape.picture.renderable !== true) {
            next.set(shape.shapeId, { status: 'unsupported', reason: inspectUnsupportedLabel(shape.picture.unsupportedReason) });
            continue;
          }
          if (target === null) {
            next.set(shape.shapeId, { status: 'unsupported', reason: '미디어 파트 없음' });
            continue;
          }
          const loaded = result.media.get(target);
          if (loaded !== undefined) {
            next.set(shape.shapeId, {
              status: 'ready',
              url: loaded.url,
              alt: shape.alt,
              ...(shape.picture.srcRect === undefined ? {} : { srcRect: shape.picture.srcRect }),
            });
          } else {
            next.set(shape.shapeId, {
              status: 'unsupported',
              reason: mediaFailureLabel(result.failures.get(target) ?? 'missing'),
            });
          }
        }
        setPptxPictures(next);
      })
      .catch(() => {
        if (!cancelled) setPptxPictures(new Map());
      });
    return () => {
      cancelled = true;
    };
  }, [doc, pptxRender, pptxPictureShapes]);

  // DOCX — drawing 런과 연결될 수 있는 inline 그림 미디어를 로드한다(A 엔진 additive fields).
  useEffect(() => {
    const images = doc.kind === 'docx' ? docxRender?.images ?? [] : [];
    const requests = images
      .filter((image) => image.renderable !== false && image.targetPartName !== null && image.anchor?.type !== 'anchor')
      .map((image) => ({ partName: image.targetPartName as string, contentType: image.contentType }));
    if (doc.kind !== 'docx' || docxRender === null || requests.length === 0) {
      setDocxMedia({ media: new Map(), failures: new Map() });
      return;
    }
    let cancelled = false;
    void loadMediaParts(doc, requests)
      .then((result) => {
        if (cancelled) return;
        setDocxMedia({ media: result.media, failures: result.failures });
      })
      .catch(() => {
        if (!cancelled) setDocxMedia({ media: new Map(), failures: new Map() });
      });
    return () => {
      cancelled = true;
    };
  }, [doc, docxRender]);

  // DOCX 그룹 0이 본문(word/document.xml)이다 — 분할·병합은 본문 직계 문단만 엔진이 허용한다.
  const canSplitMerge = groupIndex === 0;

  /* ── R1.1 M-1 / B1 — PPTX 캔버스 직접 편집 핸들러 ─────────────────── */

  const commitPptxGeometry = useCallback(
    async (shapeId: string, geometry: PptxGeometry): Promise<boolean> => {
      if (onOfficeOps === undefined) return false;
      const outcome = await onOfficeOps([geometryOp(slidePosition, shapeId, geometry, '도형 조정')]);
      return outcome.ok;
    },
    [onOfficeOps, slidePosition],
  );

  const deletePptxShape = useCallback(
    (shapeId: string): void => {
      if (onOfficeOps === undefined) return;
      void onOfficeOps([deleteOp(slidePosition, shapeId)]);
    },
    [onOfficeOps, slidePosition],
  );

  const duplicatePptxShape = useCallback(
    (shapeId: string): void => {
      if (onOfficeOps === undefined) return;
      void onOfficeOps([duplicateOp(slidePosition, shapeId)]);
    },
    [onOfficeOps, slidePosition],
  );

  const zOrderPptxShape = useCallback(
    (shapeId: string, order: 'front' | 'back' | 'forward' | 'backward'): void => {
      if (onOfficeOps === undefined) return;
      void onOfficeOps([zOrderOp(slidePosition, shapeId, order)]);
    },
    [onOfficeOps, slidePosition],
  );

  /**
   * R1.1 M-2 — PPTX 문단 인라인 편집(blur) — 문단 하나의 최소 구간 `pptx.text.edit` 1회.
   * 문단 수가 바뀌는 편집은 여기서 하지 않는다(Enter=분할·선두 Backspace=병합 1회 호출).
   */
  const commitPptxText = useCallback(
    async (item: SlideItem, paragraphIndex: number, original: string, value: string): Promise<boolean> => {
      if (onOfficeOps === undefined) return false;
      if (item.paragraphCount <= 0) {
        const op = pptxSetShapeTextOp(slidePosition, item.shapeId, [value]);
        if (op === null) return true;
        const outcome = await onOfficeOps([op]);
        return outcome.ok;
      }
      const op = pptxTextCommitOp({ slideIndex: slidePosition, shapeId: item.shapeId, paragraphIndex }, original, value);
      if (op === null) return true;
      const outcome = await onOfficeOps([op]);
      return outcome.ok;
    },
    [onOfficeOps, slidePosition],
  );

  /**
   * R1.1 M-2 — Enter 문단 분할. 대기 편집(original→value)이 있으면 `pptx.text.edit` + `pptx.paragraph.split`
   * 순서의 복수 op로 보내고, runOfficeOps가 엔진 트랜잭션으로 묶어 한 동작 = Undo 1단계로 처리한다.
   * 대기 편집이 없으면 split 1회 호출 = Undo 1단계다.
   */
  const splitPptxParagraph = useCallback(
    async (item: SlideItem, paragraphIndex: number, original: string, value: string, offset: number): Promise<PptxSplitResult> => {
      if (onOfficeOps === undefined) return { ok: false };
      const ops: PptxOp[] = [];
      if (value !== original) {
        const edit = pptxTextCommitOp({ slideIndex: slidePosition, shapeId: item.shapeId, paragraphIndex }, original, value);
        if (edit !== null) ops.push(edit);
      }
      ops.push(pptxSplitOp(slidePosition, item.shapeId, paragraphIndex, offset, value));
      const outcome = await onOfficeOps(ops);
      if (!outcome.ok) return { ok: false };
      const last = outcome.results[outcome.results.length - 1];
      const splitValue = last?.ok ? (last.value as { left?: string; right?: string }) : undefined;
      return {
        ok: true,
        ...(splitValue?.left === undefined ? {} : { left: splitValue.left }),
        ...(splitValue?.right === undefined ? {} : { right: splitValue.right }),
      };
    },
    [onOfficeOps, slidePosition],
  );

  /**
   * R1.1 M-2 — 문단 선두 Backspace 병합(오른쪽 문단 index를 받아 `paragraphIndex-1` 문단에 합친다).
   * 대기 편집이 있으면 `pptx.text.edit`(오른쪽 문단) + `pptx.paragraph.merge` 순서의 복수 op → 트랜잭션 1회.
   */
  const mergePptxParagraph = useCallback(
    async (item: SlideItem, paragraphIndex: number, original: string, value: string): Promise<PptxMergeResult> => {
      if (onOfficeOps === undefined || paragraphIndex <= 0) return { ok: false };
      const leftIndex = paragraphIndex - 1;
      const ops: PptxOp[] = [];
      if (value !== original) {
        const edit = pptxTextCommitOp({ slideIndex: slidePosition, shapeId: item.shapeId, paragraphIndex }, original, value);
        if (edit !== null) ops.push(edit);
      }
      ops.push(pptxMergeOp(slidePosition, item.shapeId, leftIndex));
      const outcome = await onOfficeOps(ops);
      if (!outcome.ok) return { ok: false };
      const last = outcome.results[outcome.results.length - 1];
      const mergeValue = last?.ok ? (last.value as { after?: string; paragraphIndex?: number }) : undefined;
      return {
        ok: true,
        ...(mergeValue?.after === undefined ? {} : { mergedText: mergeValue.after }),
        mergedIndex: typeof mergeValue?.paragraphIndex === 'number' ? mergeValue.paragraphIndex : leftIndex,
      };
    },
    [onOfficeOps, slidePosition],
  );

  /**
   * R1.1 M-3 — 여러 줄 붙여넣기. `pptx.text.edit` + `pptx.paragraph.split`×N 복수 op를 만들어
   * runOfficeOps가 엔진 트랜잭션으로 원자 실행한다(한 동작 = Undo 1단계).
   */
  const pastePptxLines = useCallback(
    async (
      item: SlideItem,
      paragraphIndex: number,
      original: string,
      value: string,
      start: number,
      end: number,
      pastedText: string,
    ): Promise<PptxPasteResult> => {
      if (onOfficeOps === undefined) return { ok: false };
      if (item.paragraphCount <= 0) {
        // 본문이 아예 없는 도형 — `pptx.shape.setText` 1회로 줄마다 문단을 만든다.
        const lines = pastedText.replace(/\r\n?/g, '\n').split('\n');
        if (lines.length <= 1) return { ok: false };
        const s = Math.min(Math.max(start, 0), value.length);
        const e = Math.min(Math.max(end, s), value.length);
        const prefix = value.slice(0, s);
        const suffix = value.slice(e);
        const paragraphs = [prefix + (lines[0] as string), ...lines.slice(1, -1), (lines[lines.length - 1] as string) + suffix];
        const op = pptxSetShapeTextOp(slidePosition, item.shapeId, paragraphs);
        if (op === null) return { ok: false };
        const outcome = await onOfficeOps([op]);
        if (!outcome.ok) return { ok: false };
        const lastLine = lines[lines.length - 1] as string;
        return { ok: true, paragraphIndex: paragraphs.length - 1, value: lastLine + suffix, caret: lastLine.length };
      }
      const plan = pptxMultilinePasteOps(
        { slideIndex: slidePosition, shapeId: item.shapeId, paragraphIndex },
        original,
        value,
        { start, end },
        pastedText,
      );
      if (plan === null) return { ok: false };
      const outcome = await onOfficeOps(plan.ops);
      if (!outcome.ok) return { ok: false };
      return { ok: true, paragraphIndex: plan.paragraphIndex, value: plan.value, caret: plan.caret };
    },
    [onOfficeOps, slidePosition],
  );

  const commitPptxTableCell = useCallback(
    async (shapeId: string, row: number, col: number, value: string): Promise<boolean> => {
      if (onOfficeOps === undefined) return false;
      const outcome = await onOfficeOps([
        {
          functionId: 'pptx.table.setCellText',
          request: { slideIndex: slidePosition, shapeId, row, col, text: value },
          label: '표 셀 편집',
        },
      ]);
      return outcome.ok;
    },
    [onOfficeOps, slidePosition],
  );

  /* ── R1.1 M-1 / B2 — DOCX 본문 인라인 편집 핸들러 ──────────────────── */

  const commitDocxTableCell = useCallback(
    async (table: number, row: number, col: number, value: string): Promise<boolean> => {
      if (onOfficeOps === undefined) return false;
      const outcome = await onOfficeOps([
        {
          functionId: 'docx.table.setCellText',
          request: { table, row, col, text: value },
          label: '표 셀 편집',
        },
      ]);
      return outcome.ok;
    },
    [onOfficeOps],
  );

  const commitDocxText = useCallback(
    async (index: number, before: string, after: string): Promise<boolean> => {
      if (onOfficeOps === undefined || group === undefined) return false;
      const op = docxTextCommitOp(group.partName, index, before, after);
      if (op === null) return true;
      const outcome = await onOfficeOps([op]);
      return outcome.ok;
    },
    [group, onOfficeOps],
  );

  const splitDocxParagraph = useCallback(
    async (index: number, offset: number, expectedText: string): Promise<DocxSplitResult> => {
      if (onOfficeOps === undefined || !canSplitMerge) return { ok: false };
      const outcome = await onOfficeOps([docxSplitOp(index, offset, expectedText)]);
      if (!outcome.ok) return { ok: false };
      const value = outcome.results[0]?.ok ? (outcome.results[0].value as { right?: string; insertedIndex?: number }) : undefined;
      return {
        ok: true,
        ...(value?.right === undefined ? {} : { right: value.right }),
        ...(value?.insertedIndex === undefined ? {} : { insertedIndex: value.insertedIndex }),
      };
    },
    [canSplitMerge, onOfficeOps],
  );

  const mergeDocxParagraph = useCallback(
    async (leftIndex: number): Promise<DocxMergeResult> => {
      if (onOfficeOps === undefined || !canSplitMerge) return { ok: false };
      const outcome = await onOfficeOps([docxMergeOp(leftIndex)]);
      if (!outcome.ok) return { ok: false };
      const value = outcome.results[0]?.ok ? (outcome.results[0].value as { after?: string; index?: number }) : undefined;
      return {
        ok: true,
        ...(value?.after === undefined ? {} : { mergedText: value.after }),
        ...(value?.index === undefined ? {} : { mergedIndex: value.index }),
      };
    },
    [canSplitMerge, onOfficeOps],
  );

  const editablePptxNode =
    slidePreview === null ? null : (
      <PptxPreview
        preview={slidePreview}
        zoom={effectiveZoom}
        mode={mode}
        slidePosition={slidePosition}
        render={pptxRender}
        selectedShapeId={selectedShapeId}
        onSelectShape={onSelectShape}
        onGeometryCommit={commitPptxGeometry}
        onDeleteShape={deletePptxShape}
        onDuplicateShape={duplicatePptxShape}
        onZOrder={zOrderPptxShape}
        onTextCommit={commitPptxText}
        onTableCellCommit={commitPptxTableCell}
        onSplit={splitPptxParagraph}
        onMerge={mergePptxParagraph}
        onPasteLines={pastePptxLines}
        onBoundary={onOfficeBoundary}
        editRequest={pptxEditRequest}
        pictures={pptxPictures}
      />
    );

  const editableDocxNode =
    docxPreview === null ? null : (
      <DocxPreview
        preview={docxPreview}
        zoom={effectiveZoom}
        partLabel={group?.label ?? ''}
        render={docxRender}
        canSplitMerge={canSplitMerge}
        onBoundary={onOfficeBoundary}
        onTextCommit={commitDocxText}
        onTableCellCommit={commitDocxTableCell}
        onSplit={splitDocxParagraph}
        onMerge={mergeDocxParagraph}
        {...(docxPage === undefined ? {} : { page: docxPage })}
        {...(selectedBlock === null ? {} : { selectedBlock })}
        {...(onSelectBlock === undefined ? {} : { onSelectBlock })}
        imageMedia={docxMedia.media}
        imageFailures={docxMedia.failures}
      />
    );

  const planBFallbackNode =
    hqBytes === null ? (
      <div className="planb-viewer__status" role="status">
        문서 바이트를 준비하는 중…
      </div>
    ) : doc.kind === 'pptx' ? (
      <PlanBPptxViewer
        bytes={hqBytes}
        slideIndex={groupIndex}
        zoom={effectiveZoom}
        slideSize={slideSize}
        fallback={editablePptxNode}
      />
    ) : (
      <PlanBDocxViewer
        bytes={hqBytes}
        zoom={effectiveZoom}
        fileName={doc.fileName}
        onFallback={() => setViewMode('edit')}
      />
    );

  const useServerRender = !desktop && serverRender !== null && !dirty;

  return (
    <section
      className={`panel panel--preview office${dragging ? ' sheet--dragging' : ''}`}
      aria-label="문서 미리보기"
      data-testid="pane-preview"
      data-kind={doc.kind}
      data-mode={mode}
      data-view-mode={viewMode}
      data-fit={fit ? 'true' : 'false'}
      onDragOver={onDragOver}
      onDragLeave={onDragLeave}
      onDrop={onDrop}
    >
      <div className="view-mode-bar" data-testid="office-view-mode-bar">
        <div className="view-mode-bar__tabs" role="tablist" aria-label="보기 모드">
          <button
            type="button"
            role="tab"
            className={`view-mode-bar__tab${viewMode === 'hq' ? ' view-mode-bar__tab--active' : ''}`}
            aria-selected={viewMode === 'hq'}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => setViewMode('hq')}
            data-testid="view-mode-hq"
          >
            원본 고화질 뷰
          </button>
          <button
            type="button"
            role="tab"
            className={`view-mode-bar__tab${viewMode === 'edit' ? ' view-mode-bar__tab--active' : ''}`}
            aria-selected={viewMode === 'edit'}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => setViewMode('edit')}
            data-testid="view-mode-edit"
          >
            편집 뷰
          </button>
        </div>
        {desktop && onReloadBytes !== undefined ? (
          <ExternalOfficeBar
            kind={doc.kind}
            fileName={doc.fileName}
            getDocumentBytes={exportDocBytes}
            onReloadBytes={onReloadBytes}
            {...(onNotice === undefined ? {} : { onNotice })}
          />
        ) : null}
      </div>

      {doc.kind === 'docx' && viewMode === 'edit' ? (
        <div className="sheet__bar" role="tablist" aria-label="구역">
          {groups.map((item) => (
            <button
              key={item.partName}
              type="button"
              role="tab"
              className="sheet__tab"
              aria-selected={item.index === groupIndex}
              onClick={() => onSelectGroup(item.index)}
              data-testid={`office-group-${item.position}`}
            >
              <span className="sheet__tab-dot" aria-hidden="true" />
              {developer ? item.label : friendlyGroupLabel(item.label)}
              {developer ? <span className="tree__meta">{item.runCount}런</span> : null}
            </button>
          ))}
        </div>
      ) : null}

      <div className={`office__workspace office__workspace--${doc.kind}`} data-testid="office-workspace">
        {doc.kind === 'pptx' ? (
          <div className="pptx-thumbs" role="tablist" aria-label="슬라이드" data-testid="pptx-thumbnails">
            {slideThumbnails.map((thumb) => (
              <button
                key={thumb.index}
                type="button"
                role="tab"
                className={`pptx-thumb${thumb.index === groupIndex ? ' pptx-thumb--active' : ''}`}
                aria-selected={thumb.index === groupIndex}
                aria-label={`슬라이드 ${thumb.position}`}
                onClick={() => onSelectGroup(thumb.index)}
                data-testid={`office-group-${thumb.position}`}
              >
                <span className="pptx-thumb__num">{thumb.position}</span>
                <span
                  className="pptx-thumb__canvas"
                  style={{ aspectRatio: `${thumb.preview.widthIn} / ${thumb.preview.heightIn}` }}
                  aria-hidden="true"
                >
                  {thumb.preview.items.map((item) => (
                    <span
                      key={item.shapeId}
                      className={`pptx-thumb__item pptx-thumb__item--${item.kind}`}
                      style={{
                        left: `${(item.x / thumb.preview.widthIn) * 100}%`,
                        top: `${(item.y / thumb.preview.heightIn) * 100}%`,
                        width: `${Math.max((item.width / thumb.preview.widthIn) * 100, 2)}%`,
                        height: `${Math.max((item.height / thumb.preview.heightIn) * 100, 2)}%`,
                      }}
                    >
                      {item.text.trim().slice(0, 24)}
                    </span>
                  ))}
                </span>
              </button>
            ))}
          </div>
        ) : null}
        <div className="office__preview" data-testid="office-preview" ref={stageRef} data-zoom={effectiveZoom}>
          {doc.kind === 'pptx' && slidePreview !== null ? (
            <span className="pptx-slide-counter" data-testid="pptx-slide-counter">
              슬라이드 {slidePosition} / {groups.length}
            </span>
          ) : null}
          {viewMode === 'hq' ? (
            <Suspense
              fallback={
                <div className="planb-viewer__status" role="status">
                  고화질 뷰어를 불러오는 중…
                </div>
              }
            >
              {useServerRender ? (
                <ServerRenderViewer
                  sessionId={serverRender.sessionId}
                  artifactId={serverRender.artifactId}
                  kind={doc.kind}
                  currentPage={slidePosition}
                  onPageChange={(page) => {
                    const target = groups.find((g) => g.position === page);
                    if (target !== undefined) onSelectGroup(target.index);
                  }}
                  zoom={effectiveZoom}
                  fallback={planBFallbackNode}
                />
              ) : (
                planBFallbackNode
              )}
            </Suspense>
          ) : (
            <>
              {editablePptxNode}
              {editableDocxNode}
            </>
          )}
        </div>
      </div>

      <div className={`office__runs${showRuns ? '' : ' office__runs--closed'}`} data-testid="office-runs">
        <div className="panel__head">
          <span>{developer ? '텍스트 런' : '텍스트'}</span>
          <span className="panel__count">
            {developer ? `${runs.length}개 · Enter로 적용` : `${runs.length}개`}
            <button
              type="button"
              className="btn btn--tiny office__runs-toggle"
              onClick={() => setShowRuns((open) => !open)}
              data-testid="toggle-runs"
              aria-expanded={showRuns}
            >
              {showRuns ? '접기' : '펼치기'}
            </button>
          </span>
        </div>
        {showRuns ? (
          <div className="office__body">
            {runs.length === 0 ? (
              <p className="card__hint">이 구역에는 편집할 수 있는 텍스트가 없습니다.</p>
            ) : (
              <table className="runs">
                <thead>
                  <tr>
                    {developer ? <th>#</th> : null}
                    {developer ? <th>주소</th> : null}
                    <th>{developer ? '텍스트' : '내용'}</th>
                    <th aria-label="적용" />
                  </tr>
                </thead>
                <tbody key={groupIndex}>
                  {runs.map((run, index) => (
                    <tr
                      key={`${groupIndex}:${index}:${run.key}`}
                      data-testid="office-run"
                      data-selected={run.key === selectedRunKey}
                      className={run.key === selectedRunKey ? 'runs__row--selected' : undefined}
                    >
                      {developer ? <td className="runs__index">{index + 1}</td> : null}
                      {developer ? (
                        <td className="runs__addr">
                          {run.shapeId === undefined ? '' : `shape ${run.shapeId} · `}
                          {`p${run.paragraphIndex + 1}/r${run.runIndex + 1}`}
                        </td>
                      ) : null}
                      <td>
                        <input
                          className="runs__input"
                          data-testid="office-run-input"
                          value={drafts[run.key] ?? applied[run.key] ?? run.text}
                          onChange={(event) => setDrafts((current) => ({ ...current, [run.key]: event.target.value }))}
                          onCompositionStart={ime.onCompositionStart}
                          onCompositionEnd={ime.onCompositionEnd}
                          onKeyDown={(event) => {
                            // 조합 중 Enter(또는 조합 직후 같은 태스크의 Enter)는 IME에 양보한다.
                            if (ime.shouldIgnoreKey(event)) return;
                            if (event.key === 'Enter') {
                              event.preventDefault();
                              void apply(run);
                            }
                          }}
                          aria-label={developer ? `런 ${index + 1} 텍스트` : `텍스트 ${index + 1}`}
                        />
                        {errors[run.key] ? <span className="runs__error">{errors[run.key]}</span> : null}
                      </td>
                      <td>
                        <button
                          type="button"
                          className="btn btn--tiny"
                          disabled={busyKey === run.key}
                          onClick={() => void apply(run)}
                          data-testid="office-run-apply"
                        >
                          적용
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        ) : null}
      </div>

      <div className="office__footer">
        <span className="chip">{doc.kind.toUpperCase()}</span>
        <span className="chip">{(sourceBytes / 1024).toFixed(1)} kB</span>
        <span className="chip" data-testid="office-dirty">{dirty ? '편집됨' : '원본'}</span>
        {fit ? <span className="chip chip--accent" data-testid="office-fit">화면 맞춤</span> : null}
        {developer ? (
          <>
            <span className="chip chip--wide" data-testid="office-document-id">{doc.identity.documentId}</span>
            <span className="chip chip--wide" data-testid="office-revision">{doc.revision().slice(0, 26)}…</span>
            <span className="chip" data-testid="office-validation">
              {doc.inventory.validation.ok ? '구조 정상' : `오류 ${doc.inventory.validation.errors.length}`}
            </span>
          </>
        ) : null}
      </div>
    </section>
  );
}
