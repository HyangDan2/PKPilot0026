/**
 * R1.3 Final B — 이미지 실렌더링 UI 슬롯.
 *
 * - PPTX: `pptx.render.inspect`의 picture{targetPartName·contentType·srcRect}와 해석 좌표를 받아
 *   슬라이드 도형 상자 안에 실제 `<img>`를 배치한다(크롭은 srcRect 비율, 회전·뒤집기는 상위 상자/이미지).
 * - DOCX: `docx.render.inspect`의 drawing 런 ↔ images[] 연결로 문단 안 inline `<img>`를 그린다.
 * - 미지원(벡터·용량 초과·대상 없음·떠 있는 개체)은 숨기지 않고 명시 배지로 보여 준다.
 * 이미지 바이트는 `loadMediaParts`가 만든 blob URL만 쓰며 외부 fetch·업로드·HTML 렌더링은 없다.
 */
import { inspectUnsupportedLabel, mediaFailureLabel } from '../lib/media-slot';
import type { LoadedMedia, MediaFailureReason } from '../lib/media-slot';
import type { DocxImageInfo } from '../lib/render-inspect';
import { Icon } from './Icon';

export type PptxPictureSlot =
  | {
      readonly status: 'ready';
      readonly url: string;
      readonly alt: string;
      readonly srcRect?: { readonly l: number; readonly t: number; readonly r: number; readonly b: number };
    }
  | { readonly status: 'unsupported'; readonly reason: string };

/** DrawingML `a:srcRect` 값(1/1000%) → 프레임 안 이미지 배치 스타일. */
export function srcRectImageStyle(
  srcRect: { readonly l: number; readonly t: number; readonly r: number; readonly b: number } | undefined,
  flipH: boolean,
  flipV: boolean,
): React.CSSProperties {
  const clamp = (value: number): number => Math.min(Math.max(value, 0), 90);
  const l = srcRect === undefined ? 0 : clamp(srcRect.l / 1000);
  const t = srcRect === undefined ? 0 : clamp(srcRect.t / 1000);
  const r = srcRect === undefined ? 0 : clamp(srcRect.r / 1000);
  const b = srcRect === undefined ? 0 : clamp(srcRect.b / 1000);
  const width = Math.max(0.05, 1 - (l + r) / 100);
  const height = Math.max(0.05, 1 - (t + b) / 100);
  const flips: string[] = [];
  if (flipH) flips.push('scaleX(-1)');
  if (flipV) flips.push('scaleY(-1)');
  return {
    position: 'absolute',
    left: `${(-l / 100 / width) * 100}%`,
    top: `${(-t / 100 / height) * 100}%`,
    width: `${(1 / width) * 100}%`,
    height: `${(1 / height) * 100}%`,
    objectFit: 'fill',
    ...(flips.length > 0 ? { transform: flips.join(' ') } : {}),
  };
}

/** PPTX 그림 도형 본문 — 슬롯이 준비되면 `<img>`, 아니면 명시 배지. */
export function PptxPictureContent({
  slot,
  flipH,
  flipV,
  shapeId,
}: {
  readonly slot: PptxPictureSlot | undefined;
  readonly flipH: boolean;
  readonly flipV: boolean;
  readonly shapeId: string;
}): React.JSX.Element {
  if (slot !== undefined && slot.status === 'ready') {
    return (
      <span className="slide__picture" data-testid={`pptx-picture-${shapeId}`} data-picture-status="ready">
        <span className="slide__picture-frame">
          <img
            src={slot.url}
            alt={slot.alt}
            draggable={false}
            style={srcRectImageStyle(slot.srcRect, flipH, flipV)}
            data-testid="pptx-picture-image"
          />
        </span>
      </span>
    );
  }
  const title = slot !== undefined && slot.status === 'unsupported' ? `그림 · ${slot.reason}` : '그림 · 미리보기 미지원';
  return (
    <span className="slide__badge" data-picture-status="unsupported" title={title}>
      그림 · 미리보기 미지원
    </span>
  );
}

/** DOCX 문단 안 inline 그림 슬롯. */
export function DocxInlineImage({
  image,
  media,
  failures,
  scale,
}: {
  readonly image: DocxImageInfo | undefined;
  readonly media: ReadonlyMap<string, LoadedMedia>;
  readonly failures: ReadonlyMap<string, MediaFailureReason>;
  readonly scale: number;
}): React.JSX.Element {
  if (image === undefined) {
    return (
      <span className="docx-inline-image--unsupported" data-testid="docx-image-unsupported" title="그림 메타데이터를 찾지 못했습니다.">
        <Icon name="image" size={12} />그림 · 정보 없음
      </span>
    );
  }
  const alt = image.docPr?.descr !== undefined && image.docPr.descr !== '' ? image.docPr.descr : image.docPr?.name ?? '문서 그림';
  // A 엔진 additive — 렌더 불가 사유(누락·비스터·용량 초과·지원하지 않는 도형)를 그대로 명시한다.
  // 중첩 그림(텍스트 상자 등)은 다른 그림으로 대체하지 않고 이 배지로만 표시한다.
  if (image.renderable === false) {
    return (
      <span
        className="docx-inline-image--unsupported"
        data-testid="docx-image-unsupported"
        data-reason={image.unsupportedReason ?? undefined}
        data-doc-name={image.docPr?.name ?? undefined}
        title={image.contentType ?? image.unsupportedReason ?? undefined}
      >
        <Icon name="image" size={12} />그림 · {inspectUnsupportedLabel(image.unsupportedReason)}
      </span>
    );
  }
  if (image.anchor?.type === 'anchor') {
    return (
      <span
        className="docx-inline-image--unsupported"
        data-testid="docx-image-floating"
        title={`떠 있는 개체(anchor) · ${alt}${image.anchor.behindDoc === true ? ' · 뒤에 배치' : ''}`}
      >
        <Icon name="image" size={12} />그림 · 떠 있는 개체(미리보기 미지원)
      </span>
    );
  }
  const loaded = image.targetPartName === null ? undefined : media.get(image.targetPartName);
  if (loaded !== undefined) {
    const widthPx = image.widthEmu === null ? undefined : Math.max(8, Math.round((image.widthEmu / 9525) * scale));
    const heightPx = image.heightEmu === null ? undefined : Math.max(8, Math.round((image.heightEmu / 9525) * scale));
    return (
      <span
        className="docx-inline-image"
        data-testid="docx-image"
        data-part={image.targetPartName ?? undefined}
        data-content-type={image.contentType ?? undefined}
        data-doc-name={image.docPr?.name ?? undefined}
      >
        <img
          src={loaded.url}
          alt={alt}
          draggable={false}
          style={widthPx === undefined ? undefined : { width: `${widthPx}px`, height: heightPx === undefined ? 'auto' : 'auto' }}
        />
      </span>
    );
  }
  const reason: MediaFailureReason =
    image.targetPartName === null ? 'missing' : failures.get(image.targetPartName) ?? 'missing';
  return (
    <span
      className="docx-inline-image--unsupported"
      data-testid="docx-image-unsupported"
      title={image.contentType ?? undefined}
    >
      <Icon name="image" size={12} />그림 · {mediaFailureLabel(reason)}
    </span>
  );
}
