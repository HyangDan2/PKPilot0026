import type { Page } from '@playwright/test';

/**
 * 기존 스펙은 엔진·검사기·명령 패널을 직접 검증하는 **테스트벤치** 화면을 전제한다.
 * WO-UI-0001 Phase 2부터 기본 화면은 일반 사용자 모드이므로, 이들 스펙은 페이지 로드 전에
 * 개발자 모드를 켜서 기존 표면을 그대로 확인한다(제품 코드 변경 없음).
 *
 * 일반 사용자 모드 자체의 검증은 `wo-ui-0001-p1.spec.ts`가 맡는다.
 */
export async function enableDeveloperMode(page: Page): Promise<void> {
  await page.addInitScript(() => {
    try {
      window.localStorage.setItem('pkpilot0026.mode', 'developer');
    } catch {
      /* 저장소 접근 불가 환경은 무시 */
    }
  });
}
