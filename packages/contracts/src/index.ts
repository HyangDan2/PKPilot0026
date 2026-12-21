/**
 * `@pkpilot0026/contracts` — Office Common Function Contract (v1.0.0, R1.0 RC 동결)
 *
 * WO-0000A Gate A0 산출물. 12개 계약 영역을 모두 타입으로 고정한다:
 *
 *  1. Function Identity          → `FunctionIdentity`
 *  2. Function Description       → `FunctionDescription`
 *  3. Input Schema               → `InputSchema`
 *  4. Output Schema              → `OutputSchema`
 *  5. Error Contract             → `ErrorContract`, `COMMON_ERROR_CODES`
 *  6. Capability                 → `Capability`, `UnsupportedHandling`
 *  7. Document Identity          → `DocumentIdentity`
 *  8. Object Identity            → `ObjectIdentity`
 *  9. Document Revision          → `DocumentRevision`
 * 10. Execution Result           → `ExecutionResult`, `ExecutionMeta`
 * 11. Unsupported Feature 해석    → `UnsupportedFeatureReport`, `UnsupportedPolicy`
 * 12. 공용 재사용 경계            → `PartStore`, `XlsxEngineSurface`, `OfficeEngine`
 *
 * 제약: DOM·Node.js `fs` 비의존 순수 TypeScript (Browser · Node · Tauri WebView 공용).
 * 이 패키지는 **타입과 상수만** 갖는다. 실행 코드는 `core`·`opc`·`pptx`·`docx`에 있다.
 */

export * from './format.js';
export * from './schema.js';
export * from './errors.js';
export * from './capability.js';
export * from './identity.js';
export * from './reference.js';
export * from './part-store.js';
export * from './result.js';
export * from './transaction.js';
export * from './command.js';
export * from './engine.js';
export * from './registry.js';
export * from './xlsx.js';
export * from './xlsx-functions.js';
export * from './runtime.js';
export * from './headless.js';
export * from './freeze.js';
