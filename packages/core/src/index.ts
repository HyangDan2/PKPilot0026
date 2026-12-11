/** @packageDocumentation
 *  @pkpilot0026/core — 공용 문서 파이프라인 코어 (PLACEHOLDER)
 *
 *  Pickle A 소유. Gate A0 이후 리더/라이터 공통 파이프라인이 들어온다.
 *  순수 TypeScript: DOM · Node.js fs 비의존(Uint8Array 기반).
 */

/** WO-0000B 스캐폴드 식별자. */
export const CORE_SCAFFOLD_VERSION = '0.0.0-scaffold' as const;

/** 패키지가 보장하는 실행 환경 — 파일 시스템·DOM에 의존하지 않는다. */
export interface RuntimeContract {
  readonly dom: false;
  readonly nodeFs: false;
  readonly io: 'Uint8Array';
}

export const CORE_RUNTIME: RuntimeContract = { dom: false, nodeFs: false, io: 'Uint8Array' };
