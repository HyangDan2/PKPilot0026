/**
 * 기존 편집 기능의 표준 단축키 (WO-UI-0001 Phase 2 요구사항 7).
 *
 * 새 기능을 만들지 않고 이미 있는 동작(저장·되돌리기·다시 실행·열기·새 문서·굵게·확대/축소)에
 * 표준 키를 연결한다. 판정은 순수 함수라 키 조합을 단위 테스트로 고정한다.
 */
export type ShortcutAction =
  | 'save'
  | 'save-as'
  | 'undo'
  | 'redo'
  | 'open'
  | 'new'
  | 'bold'
  | 'zoom-in'
  | 'zoom-out'
  | 'zoom-fit';

export interface KeyLike {
  readonly key: string;
  readonly ctrlKey?: boolean;
  readonly metaKey?: boolean;
  readonly shiftKey?: boolean;
  readonly altKey?: boolean;
  /** IME 조합 중 키다운 — 엔진 단축키(저장·되돌리기·굵게 등)를 양보한다(R1.1 Q7·X4). */
  readonly isComposing?: boolean;
  /** 일부 브라우저·WebView가 조합 중 보내는 229. */
  readonly keyCode?: number;
}

/** 조합 중 키인가 — isComposing 또는 keyCode 229. */
export function isComposingShortcutEvent(event: KeyLike): boolean {
  return event.isComposing === true || event.keyCode === 229;
}

/**
 * 키 이벤트 → 동작. 보조키(Ctrl 또는 ⌘)가 있어야 하며 Alt 조합은 브라우저·OS 메뉴에
 * 양보한다. IME 조합 중에는 모든 엔진 단축키를 양보한다. 매핑에 없는 키는 null.
 */
export function shortcutFor(event: KeyLike): ShortcutAction | null {
  if (isComposingShortcutEvent(event)) return null;
  if (event.altKey === true) return null;
  if (event.ctrlKey !== true && event.metaKey !== true) return null;
  const key = event.key.length === 1 ? event.key.toLowerCase() : event.key;

  switch (key) {
    case 's':
      return event.shiftKey === true ? 'save-as' : 'save';
    case 'z':
      return event.shiftKey === true ? 'redo' : 'undo';
    case 'y':
      return 'redo';
    case 'o':
      return 'open';
    case 'n':
      return 'new';
    case 'b':
      return 'bold';
    case '0':
      return 'zoom-fit';
    case '+':
    case '=':
      return 'zoom-in';
    case '-':
    case '_':
      return 'zoom-out';
    default:
      return null;
  }
}

/** 입력 중인 요소에서 눌린 키인지 — 굵게·되돌리기 같은 편집 단축키는 양보한다. */
export function isEditableTarget(target: EventTarget | null): boolean {
  if (target === null || typeof (target as Element).closest !== 'function') return false;
  return (
    (target as Element).closest(
      'input, textarea, select, [contenteditable=""], [contenteditable="true"], [contenteditable="plaintext-only"]',
    ) !== null
  );
}
