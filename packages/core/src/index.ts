/**
 * `@pkpilot0026/core` — 공용 문서 파이프라인 코어 (WO-0000A)
 *
 * 계약(`@pkpilot0026/contracts`)만 알고, OPC도 포맷도 모른다. 여기 있는 것은
 * 모든 엔진이 똑같이 필요로 하는 순수 조각이다:
 *
 *  - 리비전·정체성 (`revision`, `sha256`) — 콘텐츠 주소, 런타임 무관
 *  - 실행 봉투 (`result`) — 성공·실패 모두 같은 메타
 *  - 스키마 검증 (`schema-validator`) — 쓰기 전 요청 검증
 *  - 자원 한도·파트명 안전성 (`limits`)
 *  - 런타임 감지 (`runtime`)
 *
 * 순수 TypeScript: DOM · Node.js `fs` 비의존(Uint8Array 기반).
 */

export * from './sha256.js';
export * from './revision.js';
export * from './document.js';
export * from './result.js';
export * from './runtime.js';
export * from './limits.js';
export * from './schema-validator.js';
export * from './transaction.js';
export * from './batch.js';
export * from './reference-lifecycle.js';
export * from './command-result.js';
export * from './canonical.js';
export * from './headless.js';
export * from './parity.js';
export * from './function-manifest.js';
export * from './xlsx-manifest.js';

/** 패키지가 보장하는 실행 환경 — 파일 시스템·DOM에 의존하지 않는다. */
export interface RuntimeContract {
  readonly dom: false;
  readonly nodeFs: false;
  readonly io: 'Uint8Array';
}

export const CORE_RUNTIME: RuntimeContract = { dom: false, nodeFs: false, io: 'Uint8Array' };
