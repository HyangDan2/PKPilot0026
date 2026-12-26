import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';

import { mergeParagraphText, splitParagraphText } from '../lib/docx-edit';
import { TWIPS_PER_PX, isExplicitPageBreakParagraph, pageMetricsFromSection, paginateDocx } from '../lib/docx-pages';
import type { DocxPageMetrics } from '../lib/docx-pages';
import type { DocxPreview as DocxPreviewModel } from '../lib/preview';
import { docxDrawingImageMatches, docxParagraphsByIndex, docxRunVisual, runVisualCss, runVisualDataAttrs } from '../lib/render-inspect';
import type { DocxRenderInspectValue } from '../lib/render-inspect';
import type { LoadedMedia, MediaFailureReason } from '../lib/media-slot';
import { useImeGuard } from '../lib/use-ime-guard';
import { DocxInlineImage } from './ImageSlot';

const EMPTY_MEDIA: ReadonlyMap<string, LoadedMedia> = new Map();
const EMPTY_FAILURES: ReadonlyMap<string, MediaFailureReason> = new Map();

export interface DocxSplitResult {
  readonly ok: boolean;
  readonly insertedIndex?: number;
  readonly right?: string;
}

export interface DocxMergeResult {
  readonly ok: boolean;
  readonly mergedIndex?: number;
  readonly mergedText?: string;
}

interface DocxPreviewProps {
  readonly preview: DocxPreviewModel;
  readonly zoom: number;
  readonly partLabel: string;
  /** R1.2 H-1 — `docx.render.inspect` 응답(문단·런 서식). 없으면 평문 폴백. */
  readonly render?: DocxRenderInspectValue | null;
  readonly selectedBlock?: DocxBlockClick | null;
  readonly onSelectBlock?: (block: DocxBlockClick) => void;
  /** 본문 그룹인가 — 문단 분할·병합은 본문 직계 문단만 엔진이 허용한다. */
  readonly canSplitMerge?: boolean;
  /** 편집 세션 경계 — 다음 편집의 Undo 병합 체인을 끊는다(D-7). */
  readonly onBoundary?: () => void;
  /** 문단 텍스트 커밋 — `docx.text.edit` 경유. 성공 여부. */
  readonly onTextCommit?: (index: number, before: string, after: string) => Promise<boolean>;
  /** 표 셀 텍스트 커밋 — `docx.table.setCellText` 경유. 성공 여부. */
  readonly onTableCellCommit?: (table: number, row: number, col: number, value: string) => Promise<boolean>;
  /** Enter 문단 분할 — `docx.paragraph.split` 경유. */
  readonly onSplit?: (index: number, offset: number, expectedText: string) => Promise<DocxSplitResult>;
  /** 문단 선두 Backspace 병합 — `docx.paragraph.merge` 경유(왼쪽 문단 index). */
  readonly onMerge?: (leftIndex: number) => Promise<DocxMergeResult>;
  /** R1.3 — `docx.section.inspect`에서 읽은 실제 페이지 크기·여백(twips). 없으면 A4 기본값. */
  readonly page?: DocxPageMetrics;
  /** R1.3 Final B — inline 그림 미디어 슬롯(파트 이름 → blob URL/실패 사유). */
  readonly imageMedia?: ReadonlyMap<string, LoadedMedia>;
  readonly imageFailures?: ReadonlyMap<string, MediaFailureReason>;
}

export interface DocxBlockClick {
  readonly kind: 'paragraph' | 'table';
  readonly index: number;
  readonly style?: string | null;
  readonly text?: string;
  readonly rows?: number;
  readonly cols?: number;
  /** 표에서 클릭한 행(0부터). */
  readonly row?: number;
  /** 표에서 클릭한 열(0부터) — 열 삽입·삭제 기준. */
  readonly col?: number;
}

interface ParagraphEditing {
  readonly index: number;
  readonly value: string;
  readonly original: string;
  /** 병합 뒤 캐럿 위치 — 새 문단 편집기의 캐럿을 왼쪽 문단 끝에 둔다. */
  readonly caret?: number;
}

interface TableCellEditing {
  readonly table: number;
  readonly row: number;
  readonly col: number;
  readonly value: string;
  readonly original: string;
}

/**
 * DOCX 문서 프리뷰 — B307 + R1.1 M-1/B2 본문 인라인 편집.
 *
 * 본문 런을 문단·표 블록으로 조판한다. 그림·각주처럼 본문 배치를 해석하지 못하는 요소는
 * 문서를 망가뜨리지 않기 위해 **아래에 명시**하고, 빈 자리를 그린 척하지 않는다.
 *
 * R1.1 B2 직접 편집:
 *  - 문단 더블클릭 → 인라인 편집기(`docx.text.edit`)
 *  - Enter → 캐럿 위치에서 문단 분할(`docx.paragraph.split`)
 *  - 문단 선두 Backspace → 앞 문단과 병합(`docx.paragraph.merge`) — 표·sdt 경계는 엔진 거부 안내
 *  - Escape 취소·blur 커밋, 한글 IME 조합 가드(Q7)
 */
export function DocxPreview({
  preview,
  zoom,
  partLabel,
  render = null,
  selectedBlock = null,
  onSelectBlock,
  canSplitMerge = true,
  onBoundary,
  onTextCommit,
  onTableCellCommit,
  onSplit,
  onMerge,
  page,
  imageMedia = EMPTY_MEDIA,
  imageFailures = EMPTY_FAILURES,
}: DocxPreviewProps): React.JSX.Element {
  const scale = zoom / 100;
  const metrics = page ?? pageMetricsFromSection(null);
  /** 페이지 시트 — 실제 w:pgSz·w:pgMar(twips ÷ 15 = 96dpi px). */
  const width = Math.round((metrics.widthTwips / TWIPS_PER_PX) * scale);
  const pageHeight = Math.round((metrics.heightTwips / TWIPS_PER_PX) * scale);
  const marginTop = Math.round((metrics.margins.top / TWIPS_PER_PX) * scale);
  const marginRight = Math.round((metrics.margins.right / TWIPS_PER_PX) * scale);
  const marginBottom = Math.round((metrics.margins.bottom / TWIPS_PER_PX) * scale);
  const marginLeft = Math.round((metrics.margins.left / TWIPS_PER_PX) * scale);
  const contentHeight = Math.max(1, pageHeight - marginTop - marginBottom);
  /** pt → 화면 px — DOCX 페이지는 100%에서 96dpi 기준(1pt = 4/3 px). */
  const pxPerPt = scale * (96 / 72);
  /** R1.2 H-1 — 엔진 inspect 응답에서 문단별 런 서식을 찾는다. */
  const renderedParagraphs = useMemo(() => docxParagraphsByIndex(render), [render]);
  /** R1.3 Final B — drawing 런 ↔ images[] 연결(명시 필드 우선, 순서 1:1 확인 시만). */
  const drawingImages = useMemo(() => docxDrawingImageMatches(render), [render]);
  const [editing, setEditing] = useState<ParagraphEditing | null>(null);
  const [cellEditing, setCellEditing] = useState<TableCellEditing | null>(null);
  const editorRef = useRef<HTMLTextAreaElement | null>(null);
  const pagesRef = useRef<HTMLDivElement | null>(null);
  const busyRef = useRef(false);
  const ime = useImeGuard();
  /** 측정한 블록 높이(px, 현재 배율) — 페이지 나눔의 유일한 근거. */
  const [measured, setMeasured] = useState<Readonly<Record<string, number>>>({});
  const blockKeyOf = (block: DocxPreviewModel['blocks'][number]): string =>
    `${block.kind === 'paragraph' ? 'p' : 't'}-${block.index}`;

  // 블록 높이 측정 — 페이지 나눔은 근사다(블록을 쪼개지 않는다). 인라인 편집 중에는
  // 다시 나누지 않는다(편집 중 textarea가 다른 페이지로 옮겨 가면 포커스가 끊긴다).
  useLayoutEffect(() => {
    if (editing !== null || cellEditing !== null) return;
    const root = pagesRef.current;
    if (root === null) return;
    const next: Record<string, number> = {};
    root.querySelectorAll<HTMLElement>('[data-block-key]').forEach((element) => {
      const key = element.getAttribute('data-block-key');
      if (key === null) return;
      const height = Math.round(element.getBoundingClientRect().height);
      if (height > 0) next[key] = height;
    });
    setMeasured((current) => {
      const keysCurrent = Object.keys(current);
      const keysNext = Object.keys(next);
      if (keysCurrent.length === keysNext.length && keysNext.every((key) => current[key] === next[key])) return current;
      return next;
    });
  }, [preview, zoom, pageHeight, width, marginTop, marginBottom, editing]);

  const breakdown = useMemo(
    () =>
      paginateDocx(
        preview.blocks.map((block) => {
          const rendered = block.kind === 'paragraph' ? renderedParagraphs.get(block.index) : undefined;
          const explicitBreak =
            block.kind === 'paragraph' &&
            isExplicitPageBreakParagraph({ text: block.text, runs: rendered?.runs ?? block.runs.map((text) => ({ kind: 'text', text })) });
          return {
            key: blockKeyOf(block),
            heightPx: measured[blockKeyOf(block)] ?? Math.max(24, Math.round(pageHeight * 0.04)),
            // 섹션 나눔 문단과 explicit 페이지 나누기 문단(`w:br type="page"`)은 그 페이지를 닫는다.
            endsPage: block.kind === 'paragraph' && (block.hasSectionBreak === true || explicitBreak),
            // `w:pageBreakBefore` 문단은 페이지를 새로 연다.
            startsPage: block.kind === 'paragraph' && rendered?.resolved?.pageBreakBefore === true,
          };
        }),
        contentHeight,
      ),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [preview.blocks, renderedParagraphs, measured, contentHeight, pageHeight],
  );

  // 병합 뒤에는 캐럿을 왼쪽 문단 끝(원래 Backspace가 있던 경계)으로 되돌린다.
  useEffect(() => {
    if (editing?.caret === undefined) return;
    const element = editorRef.current;
    if (element === null) return;
    element.focus();
    element.setSelectionRange(editing.caret, editing.caret);
  }, [editing?.index, editing?.caret]);

  const commitText = async (index: number, original: string, value: string): Promise<boolean> => {
    if (value === original) return true;
    if (onTextCommit === undefined) return false;
    return onTextCommit(index, original, value);
  };

  const handleSplit = async (caret: number | null): Promise<void> => {
    if (editing === null || busyRef.current) return;
    busyRef.current = true;
    const { index, value, original } = editing;
    try {
      if (!(await commitText(index, original, value))) return;
      const { offset } = splitParagraphText(value, caret);
      const result = onSplit === undefined ? undefined : await onSplit(index, offset, value);
      if (result === undefined || !result.ok) {
        setEditing({ index, value, original: value });
        return;
      }
      const right = result.right ?? value.slice(offset);
      const insertedIndex = result.insertedIndex ?? index + 1;
      setEditing({ index: insertedIndex, value: right, original: right, caret: 0 });
    } finally {
      busyRef.current = false;
    }
  };

  const handleMerge = async (): Promise<void> => {
    if (editing === null || busyRef.current || !canSplitMerge) return;
    const { index, value, original } = editing;
    if (index <= 0) return;
    busyRef.current = true;
    try {
      if (!(await commitText(index, original, value))) return;
      const previous = preview.blocks.find(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph' && block.index === index - 1,
      );
      const previousText = previous?.text ?? '';
      const result = onMerge === undefined ? undefined : await onMerge(index - 1);
      if (result === undefined || !result.ok) {
        // 엔진이 거부한 경계(표·sdt 등) — App이 오류 안내를 띄운다. 편집은 그대로 이어 간다.
        setEditing({ index, value, original: value });
        return;
      }
      const mergedText = result.mergedText ?? mergeParagraphText(previousText, value);
      setEditing({
        index: result.mergedIndex ?? index - 1,
        value: mergedText,
        original: mergedText,
        caret: previousText.length,
      });
    } finally {
      busyRef.current = false;
    }
  };

  const handleEditorKey = (event: React.KeyboardEvent<HTMLTextAreaElement>): void => {
    if (editing === null) return;
    // 한글 조합 중 Enter/Backspace/Escape는 IME에 양보한다(Q7).
    // textarea는 양보만 하면 Enter가 줄바꿈을 남기므로 조합 중 Enter의 기본 동작만 막는다.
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
      handleEditorBlur();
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
      canSplitMerge &&
      editing.index > 0
    ) {
      event.preventDefault();
      void handleMerge();
    }
  };

  const handleEditorBlur = (): void => {
    if (editing === null || busyRef.current) return;
    if (!ime.canCommitOnBlur()) return;
    const { index, value, original } = editing;
    if (value === original) {
      setEditing(null);
      return;
    }
    void (async () => {
      const ok = await commitText(index, original, value);
      if (ok) {
        setEditing((current) => (current !== null && current.index === index && current.value === value ? null : current));
      }
    })();
  };

  const commitCellEditing = (): void => {
    if (cellEditing === null || busyRef.current) return;
    const { table, row, col, value, original } = cellEditing;
    if (value === original) {
      setCellEditing(null);
      return;
    }
    if (onTableCellCommit === undefined) {
      setCellEditing(null);
      return;
    }
    busyRef.current = true;
    void (async () => {
      try {
        const ok = await onTableCellCommit(table, row, col, value);
        if (ok) {
          setCellEditing((current) =>
            current !== null && current.table === table && current.row === row && current.col === col && current.value === value
              ? null
              : current,
          );
        }
      } finally {
        busyRef.current = false;
      }
    })();
  };

  const renderBlock = (block: DocxPreviewModel['blocks'][number]): React.JSX.Element => {
    if (block.kind === 'paragraph') {
      const renderedParagraph = renderedParagraphs.get(block.index);
      const renderedRuns = renderedParagraph?.runs ?? block.runs.map((text) => ({ kind: 'text', text }));
      const renderedRunList = renderedParagraphs.get(block.index)?.runs ?? [];
      const hasDrawingRun = renderedRunList.some((run) => run.kind === 'drawing');
      const explicitBreak = isExplicitPageBreakParagraph({ text: block.text, runs: renderedRuns });
      // R1.3 — 문단 정렬(`w:jc`)을 미리보기에 반영한다(엔진 `docx.paragraph.format` 결과 포함).
      const resolvedAlign = renderedParagraph?.resolved?.alignment ?? null;
      const textAlign: React.CSSProperties['textAlign'] =
        resolvedAlign === 'center'
          ? 'center'
          : resolvedAlign === 'right'
            ? 'right'
            : resolvedAlign === 'both' || resolvedAlign === 'distribute'
              ? 'justify'
              : resolvedAlign === 'left'
                ? 'left'
                : undefined;
      return (
        <p
          key={`p-${block.index}`}
          data-align={resolvedAlign ?? undefined}
          className={`docx-paragraph${block.text.trim() === '' && editing?.index !== block.index ? ' docx-paragraph--empty' : ''}${
            explicitBreak ? ' docx-paragraph--pagebreak' : ''
          }${selectedBlock?.kind === 'paragraph' && selectedBlock.index === block.index ? ' docx-paragraph--selected' : ''}`}
          data-testid={`docx-paragraph-${block.index}`}
          data-block-key={`p-${block.index}`}
          data-page-break={explicitBreak ? 'true' : undefined}
          data-style={block.style ?? undefined}
          data-editing={editing?.index === block.index ? 'true' : undefined}
          style={textAlign === undefined ? undefined : { textAlign }}
          onClick={() => onSelectBlock?.({ kind: 'paragraph', index: block.index, style: block.style, text: block.text })}
          onDoubleClick={(event) => {
            event.stopPropagation();
            onSelectBlock?.({ kind: 'paragraph', index: block.index, style: block.style, text: block.text });
            onBoundary?.();
            setCellEditing(null);
            setEditing({ index: block.index, value: block.text, original: block.text });
          }}
          title={explicitBreak ? `문단 ${block.index + 1} · 페이지 나누기` : `문단 ${block.index + 1}`}
        >
          {editing?.index === block.index ? (
            <textarea
              ref={editorRef}
              className="docx-inline-editor"
              data-testid="docx-inline-editor"
              aria-label={`문단 ${block.index + 1} 편집`}
              autoFocus
              rows={Math.max(1, editing.value.split('\n').length)}
              value={editing.value}
              onClick={(event) => event.stopPropagation()}
              onDoubleClick={(event) => event.stopPropagation()}
              onChange={(event) => {
                const value = event.target.value;
                setEditing((current) => (current === null ? current : { ...current, value }));
              }}
              onCompositionStart={ime.onCompositionStart}
              onCompositionEnd={ime.onCompositionEnd}
              onKeyDown={handleEditorKey}
              onBlur={handleEditorBlur}
            />
          ) : block.text === '' && !hasDrawingRun ? (
            explicitBreak ? (
              <span className="docx-page-break-marker" data-testid="docx-page-break-marker">
                페이지 나누기
              </span>
            ) : (
              '\u00a0'
            )
          ) : renderedRunList.length > 0 ? (
            // R1.2 H-1 — 엔진 `docx.render.inspect`의 문단 런(서식 포함). 런 경계는 B-2 미리보기 모델과 같다.
            renderedRunList.map((run, runIndex) => {
              if (run.kind === 'drawing') {
                const match = drawingImages.get(`${block.index}:${runIndex}`);
                return (
                  <DocxInlineImage
                    key={`run-${runIndex}`}
                    image={match?.image}
                    media={imageMedia}
                    failures={imageFailures}
                    scale={scale}
                  />
                );
              }
              const visual = docxRunVisual(run.format, run);
              const css = runVisualCss(visual, visual.fontSizePt === null ? null : visual.fontSizePt * pxPerPt);
              const linkTitle =
                run.hyperlink === null ? undefined : (run.hyperlink.target ?? `하이퍼링크 (${run.hyperlink.relId})`);
              return (
                <span
                  key={`run-${runIndex}`}
                  className={`docx-run${visual.link ? ' docx-run--link' : ''}`}
                  data-testid="docx-run"
                  data-run-index={runIndex}
                  {...runVisualDataAttrs(visual)}
                  style={css as React.CSSProperties}
                  title={linkTitle}
                >
                  {run.text ?? ''}
                </span>
              );
            })
          ) : block.runs.length > 0 ? (
            // R1.2 B-2 — inspect 응답이 없을 때도 엔진 런 경계(평문)를 span으로 보존한다.
            block.runs.map((run, runIndex) => (
              <span
                key={`run-${runIndex}`}
                className="docx-run"
                data-testid="docx-run"
                data-run-index={runIndex}
              >
                {run}
              </span>
            ))
          ) : (
            block.text
          )}
        </p>
      );
    }
    return (
      <table
        key={`t-${block.index}`}
        className={`docx-table${
          selectedBlock?.kind === 'table' && selectedBlock.index === block.index ? ' docx-table--selected' : ''
        }`}
        data-testid={`docx-table-${block.index}`}
        data-block-key={`t-${block.index}`}
      >
        <tbody>
          {block.table.cells.map((row, rowIndex) => (
            <tr key={rowIndex} data-row={rowIndex + 1}>
              {row.map((cell, column) => {
                const editingThisCell =
                  cellEditing !== null &&
                  cellEditing.table === block.index &&
                  cellEditing.row === rowIndex &&
                  cellEditing.col === column;
                return (
                  <td
                    key={column}
                    data-cell={`${rowIndex}:${column}`}
                    data-editing={editingThisCell ? 'true' : undefined}
                    onClick={() =>
                      onSelectBlock?.({
                        kind: 'table',
                        index: block.index,
                        rows: block.table.rows,
                        cols: block.table.cols,
                        row: rowIndex,
                        col: column,
                      })
                    }
                    onDoubleClick={(event) => {
                      event.stopPropagation();
                      onSelectBlock?.({
                        kind: 'table',
                        index: block.index,
                        rows: block.table.rows,
                        cols: block.table.cols,
                        row: rowIndex,
                        col: column,
                      });
                      onBoundary?.();
                      setEditing(null);
                      setCellEditing({
                        table: block.index,
                        row: rowIndex,
                        col: column,
                        value: cell,
                        original: cell,
                      });
                    }}
                    title={`표 ${block.index + 1} · ${rowIndex + 1}행 ${column + 1}열`}
                  >
                    {editingThisCell && cellEditing !== null ? (
                      <textarea
                        className="docx-inline-editor"
                        data-testid="docx-table-cell-editor"
                        aria-label={`표 ${block.index + 1} ${rowIndex + 1}행 ${column + 1}열 편집`}
                        autoFocus
                        rows={Math.max(1, cellEditing.value.split('\n').length)}
                        value={cellEditing.value}
                        onClick={(event) => event.stopPropagation()}
                        onDoubleClick={(event) => event.stopPropagation()}
                        onChange={(event) => {
                          const nextValue = event.target.value;
                          setCellEditing((current) => (current === null ? current : { ...current, value: nextValue }));
                        }}
                        onCompositionStart={ime.onCompositionStart}
                        onCompositionEnd={ime.onCompositionEnd}
                        onBlur={() => {
                          if (!ime.canCommitOnBlur()) return;
                          commitCellEditing();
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
                            commitCellEditing();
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
    );
  };

  const pageCount = breakdown.pages.length;
  /** 실제로 그린 inline 그림은 미지원 집계에서 뺀다 — 남은 항목만 명시한다. */
  const renderedInlineImages = Array.from(drawingImages.values()).filter(
    (match) =>
      match.image.anchor?.type !== 'anchor' &&
      match.image.renderable !== false &&
      match.image.targetPartName !== null &&
      imageMedia.has(match.image.targetPartName),
  ).length;
  const unsupportedSummary = preview.unsupported
    .map((entry) =>
      entry.label.startsWith('그림')
        ? { label: entry.label, count: Math.max(0, entry.count - renderedInlineImages) }
        : entry,
    )
    .filter((entry) => entry.count > 0);

  return (
    <div className="docx-stage" data-testid="docx-preview">
      <div
        className="docx-pages"
        ref={pagesRef}
        data-page-count={pageCount}
        data-page-width-twips={metrics.widthTwips}
        data-page-height-twips={metrics.heightTwips}
        data-page-defaulted={metrics.defaulted ? 'true' : 'false'}
      >
        {breakdown.pages.map((indices, pageIndex) => (
          <div
            key={pageIndex}
            className="docx-page docx-page-sheet"
            data-testid={`docx-page-${pageIndex}`}
            data-part={partLabel}
            style={
              {
                width: `${width}px`,
                minHeight: `${pageHeight}px`,
                '--m-top': `${marginTop}px`,
                '--m-right': `${marginRight}px`,
                '--m-bottom': `${marginBottom}px`,
                '--m-left': `${marginLeft}px`,
              } as React.CSSProperties
            }
          >
            <header
              className="docx-page-header"
              data-testid={`docx-page-header-${pageIndex}`}
              style={{ height: `${marginTop}px`, padding: `0 ${marginRight}px 0 ${marginLeft}px` }}
              aria-hidden="true"
            >
              <span className="docx-page-header__label">{partLabel}</span>
            </header>
            <div
              className="docx-page-margins"
              data-testid={`docx-margins-${pageIndex}`}
              style={{
                padding: `${marginTop}px ${marginRight}px ${marginBottom}px ${marginLeft}px`,
              }}
            >
              {pageIndex === 0 && preview.blocks.length === 0 ? (
                <p className="docx-page__empty">이 구역에는 표시할 문단이 없습니다.</p>
              ) : null}
              {indices.map((blockIndex) => {
                const block = preview.blocks[blockIndex];
                return block === undefined ? null : renderBlock(block);
              })}
            </div>
            <footer
              className="docx-page-footer"
              data-testid={`docx-page-footer-${pageIndex}`}
              style={{ height: `${marginBottom}px`, padding: `0 ${marginRight}px 0 ${marginLeft}px` }}
              aria-hidden="true"
            >
              <span className="docx-page-footer__page">
                {pageIndex + 1} / {pageCount}
              </span>
            </footer>
            <span className="docx-page-badge" aria-hidden="true">
              {pageIndex + 1} / {pageCount}
            </span>
          </div>
        ))}
      </div>
      <p className="preview__note" data-testid="docx-preview-note">
        문단 {preview.paragraphs}개 · 표 {preview.tables}개 · 페이지 {pageCount}장(근사)
        {metrics.defaulted ? ' · A4 기본' : ` · ${Math.round(metrics.widthTwips / 56.7)}×${Math.round(metrics.heightTwips / 56.7)}mm`}
        {unsupportedSummary.length === 0
          ? ''
          : ` · 미지원: ${unsupportedSummary.map((entry) => `${entry.label} ${entry.count}`).join(', ')}`}
      </p>
    </div>
  );
}
