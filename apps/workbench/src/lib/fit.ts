/**
 * 화면 맞춤(Fit) 배율 — PPTX 슬라이드(960px)·DOCX 페이지(794px)처럼 고정 폭으로 그리는
 * 캔버스를 **가로 스크롤 없이** 스테이지 폭에 맞춘다 (WO-UI-0001 Phase 2 요구사항 5).
 *
 * 확대가 필요하면 사용자가 줌을 직접 올린다. 맞춤은 "줄이기만" 한다(최대 100%).
 */
export function fitScale(containerWidth: number, baseWidth: number, padding = 32, min = 0.2, max = 1): number {
  if (containerWidth <= 0 || baseWidth <= 0) return min;
  const available = containerWidth - padding;
  if (available <= 0) return min;
  const scale = Math.min(max, Math.max(min, available / baseWidth));
  return Math.round(scale * 1000) / 1000;
}
