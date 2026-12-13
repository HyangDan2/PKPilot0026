/**
 * 창 닫기 Guard — 웹과 데스크톱의 **종료 제약 차이**(WO-UI-0001 §7).
 *
 * 두 런타임은 닫기 확인을 같은 방식으로 할 수 없다:
 *
 * - **웹**: `beforeunload`가 유일한 수단이고, 브라우저는 이 핸들러 안에서 우리 UI를 그릴 수
 *   없게 한다. 문구도 브라우저가 정하며(일부 브라우저는 문구를 무시), 사용자가 실제로 떠날지
 *   물음은 브라우저가 결정한다. 그래서 웹에서는 "저장 / 버리기 / 취소" 3-way 다이얼로그를
 *   띄울 수 없고, `beforeunload`로 **이탈을 붙잡기만** 한다. 3-way 선택은 앱 안에서
 *   새 문서/열기/드롭처럼 페이지가 살아 있는 경로에서 제공한다.
 * - **데스크톱(Tauri)**: `onCloseRequested`에서 `preventDefault()`로 창 닫기를 멈추고 앱 안에
 *   다이얼로그를 띄울 수 있다. 사용자가 "저장 후 닫기"를 고르면 승인 플래그를 세운 뒤
 *   `close()`를 호출해 같은 이벤트가 다시 막지 않게 한다.
 *
 * `@tauri-apps/*`는 동적 import만 한다 — 웹 번들은 이 코드 경로를 실행하지 않는다.
 */
import { isTauriRuntime } from './file-access';

/**
 * `beforeunload` 가드 등록. `shouldBlock()`이 true일 때만 브라우저에 이탈 확인을 요청한다.
 * 돌려준 함수로 해제한다.
 */
export function registerBeforeUnloadGuard(shouldBlock: () => boolean): () => void {
  if (typeof window === 'undefined') return () => undefined;
  const handler = (event: BeforeUnloadEvent): void => {
    if (!shouldBlock()) return;
    event.preventDefault();
    // 구형 브라우저 호환 — 같은 뜻을 returnValue로도 전달한다.
    event.returnValue = '';
  };
  window.addEventListener('beforeunload', handler);
  return () => window.removeEventListener('beforeunload', handler);
}

export interface DesktopCloseGuardOptions {
  /** 지금 닫기를 막아야 하는가(미저장 변경·저장 중·활성 Transaction). */
  readonly shouldBlock: () => boolean;
  /** 막았을 때 앱 안에서 3-way 다이얼로그를 띄우는 콜백. */
  readonly onBlocked: () => void;
}

/**
 * 데스크톱 창 닫기 요청 가드. Tauri 런타임이 아니면 아무 것도 하지 않는다(해제 함수만 돌려준다).
 */
export async function registerDesktopCloseGuard(
  options: DesktopCloseGuardOptions,
): Promise<() => void> {
  if (!isTauriRuntime()) return () => undefined;
  const { getCurrentWindow } = await import('@tauri-apps/api/window');
  const current = getCurrentWindow();
  const unlisten = await current.onCloseRequested((event) => {
    if (!options.shouldBlock()) return;
    // 브라우저의 beforeunload처럼 "물어보기만" 하지 않고 닫기를 멈춘 뒤 앱 UI로 되돌린다.
    event.preventDefault();
    options.onBlocked();
  });
  return unlisten;
}

/** 승인된 닫기를 실제로 수행한다(가드가 다시 막지 않도록 호출자가 플래그를 먼저 세운다). */
export async function requestDesktopClose(): Promise<void> {
  if (!isTauriRuntime()) return;
  const { getCurrentWindow } = await import('@tauri-apps/api/window');
  await getCurrentWindow().close();
}

/**
 * 창 닫기 실패를 사람이 읽고 **다시 시도할 수 있는** 문장으로 만든다(F2).
 *
 * 권한 부족(`core:window:allow-close` 누락)·이벤트 루프 오류·WebView 종료 거절이 모두 이 경로로
 * 온다. 조용히 삼키면 창이 안 닫힌 것을 사용자가 모르므로 호출자는 이 문장을 배너로 남긴다.
 */
export function closeFailureMessage(cause: unknown): string {
  const detail = cause instanceof Error ? cause.message : String(cause);
  return `창을 닫지 못했습니다(${detail}). 저장 상태와 편집 내용은 그대로이니 다시 닫기를 시도하거나 저장한 뒤 앱을 종료하세요.`;
}
