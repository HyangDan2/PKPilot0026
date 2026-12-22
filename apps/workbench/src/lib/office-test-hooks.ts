/**
 * R1.2 m-8 — E2E 실패 주입 전용 테스트 훅 모듈(**개발 서버 한정**).
 *
 * `lib/office-edit`의 `applyTestHooks`가 `import.meta.env.DEV`일 때만 동적으로 불러온다.
 * 프로덕션 빌드(`vite build`)에서는 그 분기가 정적으로 제거되어 이 모듈이 어떤 청크로도
 * 방출되지 않는다 — `apps/workbench/dist` 전체 grep 0건(JS·소스맵 포함).
 *
 * ── Duet 감사 4항목 ───────────────────────────────────────────────
 * 1. 도달 가능성: 프로덕션 번들에서는 호출부(office-edit.ts `if (!import.meta.env.DEV) return ops;`)
 *    이후 동적 import가 dead-code 제거되어 이 모듈에 도달할 경로가 없다. DEV 개발 서버에서만
 *    도달 가능하다(m-8 실패 주입 E2E 1건이 사용).
 * 2. 미설정 경로 무변경: `globalThis.__pkpilot0026OfficeTestHooks`가 없거나 `transformOps`가
 *    없으면 `ops`를 그대로 돌려준다. 제품 로직·분기·에러 처리·트랜잭션 경로 변경 0.
 * 3. 전역 오염: 이 모듈은 기존 전역 `__pkpilot0026OfficeTestHooks`를 **읽기만** 한다. 미설정 시
 *    새 전역을 만들지 않고, 설정·해제는 테스트 스펙이 한다.
 * 4. 신뢰 경계: DEV 서버에서만 도달 가능하며, 전역 값은 같은 페이지 컨텍스트의 스크립트(Playwright
 *    `page.evaluate`, DevTools)만 설정할 수 있다. 파일·네트워크 같은 외부 입력은 이 전역에 접근하지
 *    못한다. `transformOps`는 엔진에 넘길 op 목록만 가공하며, 엔진의 스키마·검증·권한 경계는 그대로다
 *    (예: split offset 999 → 엔진이 INVALID_REQUEST로 실제 거부).
 */
import type { OfficeOp } from './office-edit';

/** Playwright 스펙이 설정하는 실패 주입 훅. */
export interface OfficeOpsTestHooks {
  /** 실행 직전 op 목록을 가공해 돌려준다(예: 중간 split 요청의 offset을 범위 밖으로 바꿔 엔진이 거부하게). */
  readonly transformOps?: (ops: readonly OfficeOp[]) => readonly OfficeOp[];
}

/**
 * 전역 테스트 훅이 설정된 경우에만 op 목록을 가공해 돌려준다.
 * 미설정 시 `ops` 그대로 — 호출부는 기존과 동일하게 동작한다.
 */
export function applyOfficeTestHooks(ops: readonly OfficeOp[]): readonly OfficeOp[] {
  const hooks = (globalThis as { __pkpilot0026OfficeTestHooks?: OfficeOpsTestHooks })
    .__pkpilot0026OfficeTestHooks;
  return hooks?.transformOps === undefined ? ops : hooks.transformOps(ops);
}
