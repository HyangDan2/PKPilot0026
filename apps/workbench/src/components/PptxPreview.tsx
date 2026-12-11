import type { SlidePreview } from '../lib/preview';

interface PptxPreviewProps {
  readonly preview: SlidePreview;
  readonly zoom: number;
  readonly selectedShapeId: string | null;
  readonly onSelectShape: (shapeId: string) => void;
}

/**
 * PPTX 슬라이드 프리뷰 — B305.
 *
 * 도형을 실제 슬라이드 좌표(EMU → 인치)로 배치한다. 표현할 수 없는 요소(그림 바이트,
 * 차트, SmartArt)는 **빈 칸으로 두지 않고** 이름표가 붙은 상자로 그려 "미지원"임을 밝힌다.
 */
export function PptxPreview({ preview, zoom, selectedShapeId, onSelectShape }: PptxPreviewProps): React.JSX.Element {
  const scale = zoom / 100;
  const width = Math.round(960 * scale);
  const height = Math.round((960 * preview.heightIn) / preview.widthIn * scale);

  return (
    <div className="slide-stage" data-testid="pptx-preview">
      <div
        className="slide"
        style={{ width: `${width}px`, height: `${height}px` }}
        data-slide-width={preview.widthIn.toFixed(2)}
        data-slide-height={preview.heightIn.toFixed(2)}
      >
        {preview.items.length === 0 ? <p className="slide__empty">이 슬라이드에 배치할 수 있는 도형이 없습니다.</p> : null}
        {preview.items.map((item) => {
          const style: React.CSSProperties = {
            left: `${(item.x / preview.widthIn) * 100}%`,
            top: `${(item.y / preview.heightIn) * 100}%`,
            width: `${Math.max((item.width / preview.widthIn) * 100, 0.6)}%`,
            height: `${Math.max((item.height / preview.heightIn) * 100, 0.6)}%`,
          };
          const selected = item.shapeId === selectedShapeId;
          const className = `slide__item slide__item--${item.kind}${selected ? ' slide__item--selected' : ''}`;
          return (
            <button
              key={item.shapeId}
              type="button"
              className={className}
              style={style}
              onClick={() => onSelectShape(item.shapeId)}
              data-testid={`slide-item-${item.shapeId}`}
              data-kind={item.kind}
              title={`${item.name ?? item.shapeId} · ${item.kind}`}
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
              {item.text !== '' && item.kind !== 'table' ? <span className="slide__text">{item.text}</span> : null}
            </button>
          );
        })}
      </div>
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
