import type { SlidePreview } from '../lib/preview';
import type { UiMode } from '../lib/ui-mode';

interface PptxPreviewProps {
  readonly preview: SlidePreview;
  readonly zoom: number;
  readonly selectedShapeId: string | null;
  readonly onSelectShape: (shapeId: string) => void;
  /** 일반 모드에서는 내부 도형 이름(`Rectangle 3 · shape`)을 화면에 드러내지 않는다(F3). */
  readonly mode?: UiMode;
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

/**
 * PPTX 슬라이드 프리뷰 — B305.
 *
 * 도형을 실제 슬라이드 좌표(EMU → 인치)로 배치한다. 표현할 수 없는 요소(그림 바이트,
 * 차트, SmartArt)는 **빈 칸으로 두지 않고** 이름표가 붙은 상자로 그려 "미지원"임을 밝힌다.
 * 이름표(`Rectangle 3 · shape` 같은 내부 라벨)는 개발자 모드에서만 붙는다.
 */
export function PptxPreview({
  preview,
  zoom,
  selectedShapeId,
  onSelectShape,
  mode = 'standard',
}: PptxPreviewProps): React.JSX.Element {
  const scale = zoom / 100;
  const width = Math.round(960 * scale);
  const height = Math.round((960 * preview.heightIn) / preview.widthIn * scale);
  const developer = mode === 'developer';

  return (
    <div className="slide-stage" data-testid="pptx-preview">
      <div
        className="slide"
        style={{ width: `${width}px`, height: `${height}px` }}
        data-slide-width={preview.widthIn.toFixed(2)}
        data-slide-height={preview.heightIn.toFixed(2)}
      >
        {preview.items.length === 0 ? <p className="slide__empty">이 슬라이드에 배치할 수 있는 도형이 없습니다.</p> : null}
        {preview.items.map((item, index) => {
          const style: React.CSSProperties = {
            left: `${(item.x / preview.widthIn) * 100}%`,
            top: `${(item.y / preview.heightIn) * 100}%`,
            width: `${Math.max((item.width / preview.widthIn) * 100, 0.6)}%`,
            height: `${Math.max((item.height / preview.heightIn) * 100, 0.6)}%`,
          };
          const selected = item.shapeId === selectedShapeId;
          const className = `slide__item slide__item--${item.kind}${selected ? ' slide__item--selected' : ''}`;
          const friendly = FRIENDLY_KIND[item.kind] ?? '요소';
          // 일반 모드: "도형 3" 수준의 사용자 말. 개발자 모드: 엔진 이름·종류 그대로.
          const label = developer ? `${item.name ?? item.shapeId} · ${item.kind}` : `${friendly} ${index + 1}`;
          return (
            <button
              key={item.shapeId}
              type="button"
              className={className}
              style={style}
              onClick={() => onSelectShape(item.shapeId)}
              data-testid={`slide-item-${item.shapeId}`}
              data-kind={item.kind}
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
