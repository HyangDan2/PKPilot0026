import { useEffect, useRef } from 'react';
import type { RefObject } from 'react';

import { isComposingKeyEvent } from './composition';

const FOCUSABLE =
  'a[href], button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])';

function focusables(root: HTMLElement): HTMLElement[] {
  return Array.from(root.querySelectorAll<HTMLElement>(FOCUSABLE)).filter(
    (element) => element.getClientRects().length > 0,
  );
}

/**
 * 모달·드로어 포커스 트랩 (WO-UI-0001 Phase 2 요구사항 2).
 *
 * - 켜지면 첫 포커스 가능 요소로 옮기고, Tab/Shift+Tab이 컨테이너 밖으로 나가지 않게 한다.
 * - Esc는 `onEscape`로 넘긴다(없으면 무시).
 * - 꺼지면 열기 전 요소로 포커스를 돌려준다.
 *
 * `onEscape`는 ref로 읽어, 렌더마다 새 함수를 넘겨도 트랩이 다시 걸리지 않게 한다.
 */
export function useFocusTrap(
  ref: RefObject<HTMLElement | null>,
  active: boolean,
  onEscape?: () => void,
): void {
  const escapeRef = useRef(onEscape);
  escapeRef.current = onEscape;

  useEffect(() => {
    if (!active) return;
    const root = ref.current;
    if (root === null) return;
    const previous = document.activeElement instanceof HTMLElement ? document.activeElement : null;
    if (!root.contains(document.activeElement)) {
      const first = focusables(root)[0] ?? root;
      if (root.tabIndex < 0) root.tabIndex = -1;
      first.focus({ preventScroll: true });
    }

    const onKeyDown = (event: KeyboardEvent): void => {
      // IME 조합 중 Esc/Tab은 조합 처리가 먼저다 — 다이얼로그를 닫거나 포커스를 옮기지 않는다.
      if (isComposingKeyEvent(event)) return;
      if (event.key === 'Escape') {
        if (escapeRef.current !== undefined) {
          event.preventDefault();
          event.stopPropagation();
          escapeRef.current();
        }
        return;
      }
      if (event.key !== 'Tab') return;
      const items = focusables(root);
      if (items.length === 0) {
        event.preventDefault();
        root.focus({ preventScroll: true });
        return;
      }
      const head = items[0] as HTMLElement;
      const tail = items[items.length - 1] as HTMLElement;
      const current = document.activeElement;
      if (event.shiftKey) {
        if (current === head || !root.contains(current)) {
          event.preventDefault();
          tail.focus();
        }
        return;
      }
      if (current === tail || !root.contains(current)) {
        event.preventDefault();
        head.focus();
      }
    };

    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('keydown', onKeyDown, true);
      previous?.focus({ preventScroll: true });
    };
  }, [active, ref]);
}
