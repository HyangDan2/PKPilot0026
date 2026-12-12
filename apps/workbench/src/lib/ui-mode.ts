import { useCallback, useEffect, useState } from 'react';

/**
 * 일반 사용자 모드 / 개발자 모드 (WO-UI-0001 Phase 2 요구사항 3).
 *
 * - `standard`: 문서·저장 상태·편집 도구·사용자 경고만 보인다. 엔진 이름, Gate, functionId,
 *   Revision, JSON, 파트·OPC 같은 개발자 내부 정보는 화면에 나오지 않는다.
 * - `developer`: 엔진 검증용 표면(검사기·명령 패널·배치·트랜잭션·런 주소·리비전)을 모두 연다.
 *
 * 선택은 localStorage에 남겨 다음 실행에도 유지한다. 기본값은 `standard` — 처음 여는
 * 일반 사용자가 테스트벤치 화면을 보지 않게 한다.
 */
export type UiMode = 'standard' | 'developer';

const STORAGE_KEY = 'pkpilot0026.mode';

export const DEFAULT_MODE: UiMode = 'standard';

/** 저장값을 읽는다. 알 수 없는 값·저장소 접근 실패는 기본값(일반 모드)으로 돌린다. */
export function parseUiMode(raw: unknown): UiMode {
  return raw === 'developer' || raw === 'standard' ? raw : DEFAULT_MODE;
}

export function readUiMode(): UiMode {
  try {
    return parseUiMode(window.localStorage.getItem(STORAGE_KEY));
  } catch {
    return DEFAULT_MODE;
  }
}

export function writeUiMode(mode: UiMode): void {
  try {
    window.localStorage.setItem(STORAGE_KEY, mode);
  } catch {
    /* 저장 실패는 무시 — 이번 세션의 모드는 유지된다 */
  }
}

export function useUiMode(): { mode: UiMode; setMode: (mode: UiMode) => void; toggle: () => void } {
  const [mode, setModeState] = useState<UiMode>(readUiMode);

  useEffect(() => {
    writeUiMode(mode);
    document.documentElement.dataset['mode'] = mode;
  }, [mode]);

  const setMode = useCallback((next: UiMode) => setModeState(parseUiMode(next)), []);
  const toggle = useCallback(
    () => setModeState((current) => (current === 'developer' ? 'standard' : 'developer')),
    [],
  );

  return { mode, setMode, toggle };
}
