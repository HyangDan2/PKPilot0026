import { useEffect, useRef, useState } from 'react';

import { mergeParagraphText, splitParagraphText } from '../lib/docx-edit';
import type { DocxPreview as DocxPreviewModel } from '../lib/preview';
import { docxParagraphsByIndex, docxRunVisual, runVisualCss, runVisualDataAttrs } from '../lib/render-inspect';
import type { DocxRenderInspectValue } from '../lib/render-inspect';
import { useImeGuard } from '../lib/use-ime-guard';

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
  readonly selectedBlock?: { kind: 'paragraph' | 'table'; index: number } | null;
  readonly onSelectBlock?: (block: { kind: 'paragraph' | 'table'; index: number }) => void;
  /** 본문 그룹인가 — 문단 분할·병합은 본문 직계 문단만 엔진이 허용한다. */
  readonly canSplitMerge?: boolean;
  /** 편집 세션 경계 — 다음 편집의 Undo 병합 체인을 끊는다(D-7). */
  readonly onBoundary?: () => void;
  /** 문단 텍스트 커밋 — `docx.text.edit` 경유. 성공 여부. */
  readonly onTextCommit?: (index: number, before: string, after: string) => Promise<boolean>;
  /** Enter 문단 분할 — `docx.paragraph.split` 경유. */
  readonly onSplit?: (index: number, offset: number, expectedText: string) => Promise<DocxSplitResult>;
  /** 문단 선두 Backspace 병합 — `docx.paragraph.merge` 경유(왼쪽 문단 index). */
  readonly onMerge?: (leftIndex: number) => Promise<DocxMergeResult>;
}

interface ParagraphEditing {
  readonly index: number;
  readonly value: string;
  readonly original: string;
  /** 병합 뒤 캐럿 위치 — 새 문단 편집기의 캐럿을 왼쪽 문단 끝에 둔다. */
  readonly caret?: number;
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
  onSplit,
  onMerge,
}: DocxPreviewProps): React.JSX.Element {
  const scale = zoom / 100;
  const width = Math.round(794 * scale);
  /** pt → 화면 px — DOCX 페이지는 100%에서 96dpi 기준(1pt = 4/3 px). */
  const pxPerPt = scale * (96 / 72);
  /** R1.2 H-1 — 엔진 inspect 응답에서 문단별 런 서식을 찾는다. */
  const renderedParagraphs = docxParagraphsByIndex(render);
  const [editing, setEditing] = useState<ParagraphEditing | null>(null);
  const editorRef = useRef<HTMLTextAreaElement | null>(null);
  const busyRef = useRef(false);
  const ime = useImeGuard();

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

  return (
    <div className="docx-stage" data-testid="docx-preview">
      <div className="docx-page" style={{ width: `${width}px` }} data-part={partLabel}>
        {preview.blocks.length === 0 ? <p className="docx-page__empty">이 구역에는 표시할 문단이 없습니다.</p> : null}
        {preview.blocks.map((block) =>
          block.kind === 'paragraph' ? (
            <p
              key={`p-${block.index}`}
              className={`docx-paragraph${block.text.trim() === '' && editing?.index !== block.index ? ' docx-paragraph--empty' : ''}${
                selectedBlock?.kind === 'paragraph' && selectedBlock.index === block.index ? ' docx-paragraph--selected' : ''
              }`}
              data-testid={`docx-paragraph-${block.index}`}
              data-style={block.style ?? undefined}
              data-editing={editing?.index === block.index ? 'true' : undefined}
              onClick={() => onSelectBlock?.({ kind: 'paragraph', index: block.index })}
              onDoubleClick={(event) => {
                event.stopPropagation();
                onSelectBlock?.({ kind: 'paragraph', index: block.index });
                onBoundary?.();
                setEditing({ index: block.index, value: block.text, original: block.text });
              }}
              title={`문단 ${block.index + 1}`}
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
              ) : block.text === '' ? (
                '\u00a0'
              ) : (renderedParagraphs.get(block.index)?.runs.length ?? 0) > 0 ? (
                // R1.2 H-1 — 엔진 `docx.render.inspect`의 문단 런(서식 포함). 런 경계는 B-2 미리보기 모델과 같다.
                (renderedParagraphs.get(block.index)?.runs ?? []).map((run, runIndex) => {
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
          ) : (
            <table key={`t-${block.index}`} className="docx-table" data-testid={`docx-table-${block.index}`}>
              <tbody>
                {block.table.cells.map((row, rowIndex) => (
                  <tr key={rowIndex}>
                    {row.map((cell, column) => (
                      <td
                        key={column}
                        onClick={() => onSelectBlock?.({ kind: 'table', index: block.index })}
                        title={`표 ${block.index + 1} · ${rowIndex + 1}행 ${column + 1}열`}
                      >
                        {cell}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          ),
        )}
      </div>
      <p className="preview__note" data-testid="docx-preview-note">
        문단 {preview.paragraphs}개 · 표 {preview.tables}개
        {preview.unsupported.length === 0
          ? ''
          : ` · 미지원: ${preview.unsupported.map((entry) => `${entry.label} ${entry.count}`).join(', ')}`}
      </p>
    </div>
  );
}
