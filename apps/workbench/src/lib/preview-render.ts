/**
 * R1.2 H-1 — `pptx.render.inspect` 응답을 PPTX 미리보기 모델에 적용하는 래퍼.
 *
 * 기본 미리보기(`buildSlidePreview`)는 엔진 인벤토리(`doc.shapes()`)의 원시 좌표를 쓴다.
 * 그룹 자식의 원시 좌표는 그룹 로컬 좌표라서 그룹 ext≠chExt일 때 배율이 빠진다. 이 모듈은
 * `pptx.render.inspect`가 그룹 체인까지 합성해 돌려준 `transform.resolved`로 배치를 덮어쓰고,
 * 해석할 수 없는 퇴화 그룹(`resolved: null`)의 자식은 원시 좌표로 그리지 않고 제외한다.
 *
 * 미리보기 기본 모델(`preview.ts`)은 그대로 두고 이 파일에서만 응답을 겹친다 — B-2 미리보기
 * 보강과의 병합 지점을 최소화하기 위해서다.
 */
import type { OfficeDocument } from './office';
import { buildSlidePreview } from './preview';
import type { SlideItem, SlidePreview } from './preview';
import { findPptxRenderShape, pptxShapesByKey } from './render-inspect';
import type { PptxRenderInspectValue } from './render-inspect';

const EMU_PER_INCH = 914_400;

export function buildSlidePreviewWithRender(
  doc: OfficeDocument,
  slideIndex: number,
  size: { widthIn: number; heightIn: number },
  render?: PptxRenderInspectValue | null,
): SlidePreview {
  const base = buildSlidePreview(doc, slideIndex, size);
  if (render === null || render === undefined) return base;
  const renderedShapes = pptxShapesByKey(render);
  if (renderedShapes.size === 0) return base;

  const items: SlideItem[] = [];
  let unresolvedGroupChildren = 0;
  let resolvedGroups = 0;
  for (const item of base.items) {
    const rendered = findPptxRenderShape(renderedShapes, item);
    const resolved = rendered?.transform?.resolved ?? null;
    const unresolvedGroupChild =
      rendered !== undefined && rendered.transform !== null && resolved === null && rendered.depth > 0;
    if (unresolvedGroupChild) {
      unresolvedGroupChildren += 1;
      continue;
    }
    if (resolved === null) {
      items.push(item);
      continue;
    }
    if (item.kind === 'group') resolvedGroups += 1;
    items.push({
      ...item,
      x: resolved.x / EMU_PER_INCH,
      y: resolved.y / EMU_PER_INCH,
      width: resolved.cx / EMU_PER_INCH,
      height: resolved.cy / EMU_PER_INCH,
      rotation: resolved.rotation,
    });
  }

  // render.inspect가 그룹 좌표를 해석했으므로 "그룹 도형" 미지원 카운트를 뺀다(해석된 그룹만큼).
  const unsupported = base.unsupported
    .map((entry) => (entry.label === '그룹 도형' ? { ...entry, count: Math.max(0, entry.count - resolvedGroups) } : entry))
    .filter((entry) => entry.count > 0);
  return { ...base, items, unsupported, withoutGeometry: base.withoutGeometry + unresolvedGroupChildren };
}
