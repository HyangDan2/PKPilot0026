import type { DocxPreview } from '../lib/preview';

interface DocxPreviewProps {
  readonly preview: DocxPreview;
  readonly zoom: number;
  readonly partLabel: string;
  readonly onSelectBlock?: (block: { kind: 'paragraph' | 'table'; index: number }) => void;
}

/**
 * DOCX 문서 프리뷰 — B307.
 *
 * 본문 런을 문단·표 블록으로 조판한다. 그림·각주처럼 본문 배치를 해석하지 못하는 요소는
 * 문서를 망가뜨리지 않기 위해 **아래에 명시**하고, 빈 자리를 그린 척하지 않는다.
 */
export function DocxPreview({ preview, zoom, partLabel, onSelectBlock }: DocxPreviewProps): React.JSX.Element {
  const scale = zoom / 100;
  const width = Math.round(794 * scale);

  return (
    <div className="docx-stage" data-testid="docx-preview">
      <div className="docx-page" style={{ width: `${width}px` }} data-part={partLabel}>
        {preview.blocks.length === 0 ? <p className="docx-page__empty">이 구역에는 표시할 문단이 없습니다.</p> : null}
        {preview.blocks.map((block) =>
          block.kind === 'paragraph' ? (
            <p
              key={`p-${block.index}`}
              className={`docx-paragraph${block.text.trim() === '' ? ' docx-paragraph--empty' : ''}`}
              data-testid={`docx-paragraph-${block.index}`}
              onClick={() => onSelectBlock?.({ kind: 'paragraph', index: block.index })}
              title={`문단 ${block.index + 1}`}
            >
              {block.text === '' ? '\u00a0' : block.text}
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
