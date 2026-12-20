import { useCallback, useRef } from 'react';

import { CompositionTracker, type CompositionKeyLike } from './composition';

export interface ImeGuard {
  /** 이 키다운을 양보해야 하는가(조합 중·조합 직후·isComposing/keyCode 229). */
  readonly shouldIgnoreKey: (event: CompositionKeyLike) => boolean;
  /** blur 커밋 가드 — 조합 중에는 false. */
  readonly canCommitOnBlur: () => boolean;
  readonly onCompositionStart: () => void;
  readonly onCompositionEnd: () => void;
}

/**
 * 입력 컴포넌트용 IME 조합 가드 훅.
 *
 * `onCompositionStart`/`onCompositionEnd`를 입력 요소에 그대로 연결하고,
 * Enter·Esc·단축키 처리 전에 `shouldIgnoreKey(event)`로 일찍 돌아간다.
 */
export function useImeGuard(): ImeGuard {
  const ref = useRef<CompositionTracker | null>(null);
  if (ref.current === null) ref.current = new CompositionTracker();
  const tracker = ref.current;

  const shouldIgnoreKey = useCallback((event: CompositionKeyLike) => tracker.shouldIgnoreKey(event), [tracker]);
  const canCommitOnBlur = useCallback(() => tracker.canCommitOnBlur(), [tracker]);
  const onCompositionStart = useCallback(() => tracker.start(), [tracker]);
  const onCompositionEnd = useCallback(() => tracker.end(), [tracker]);

  return { shouldIgnoreKey, canCommitOnBlur, onCompositionStart, onCompositionEnd };
}
