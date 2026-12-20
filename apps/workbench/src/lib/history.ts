/**
 * XLSX 히스토리 표시 기본값 — R1.1 D-7.
 *
 * R1.1에서 XLSX Undo/Redo는 PPTX·DOCX와 같은 공용 엔진 히스토리
 * (`xlsx.history.undo/redo/state` → `DocumentKernel`)로 일원화했다. 워크벤치가 따로 쌓는
 * 문서 스냅샷 스택은 없다 — 상태 표시는 엔진이 돌려준 `HistoryState`만 쓴다.
 */
import type { HistoryState } from '@pkpilot0026/contracts';

/** 히스토리 상태 기본값(문서를 열기 전·세션 생성 전). */
export function emptyHistory(): HistoryState {
  return { canUndo: false, canRedo: false, undoDepth: 0, redoDepth: 0, revision: '' };
}
