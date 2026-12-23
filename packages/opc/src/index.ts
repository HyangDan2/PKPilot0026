/**
 * `@pkpilot0026/opc` — OPC(Open Packaging Conventions) 계층
 *
 * WO-0000A Gate A0 산출물. ZIP 컨테이너와 관계 그래프를 다루는 유일한 장소다.
 *
 * 채택 OSS:
 *  - `fflate@0.8.4` (MIT, 의존성 0) — 결정론적 ZIP 읽기/쓰기
 *  - `fast-xml-parser@5.12.1` (MIT) — well-formedness 검증과 구조 조회 전용.
 *    **쓰기(직렬화)에는 쓰지 않는다** — 원본 바이트 보존 원칙.
 *
 * 순수 TypeScript: DOM · Node.js `fs` 비의존(`Uint8Array` 기반).
 */

export * from './errors.js';
export * from './zip.js';
export * from './xml.js';
export * from './element.js';
export * from './base64.js';
export * from './ppt-xml.js';
export * from './ppt-text.js';
export * from './ppt-shape-ops.js';
export * from './ppt-format-ops.js';
export * from './docx-xml.js';
export * from './docx-format-ops.js';
export * from './docx-text.js';
export * from './chart-xml.js';
export * from './layout-xml.js';
export * from './cross-run.js';
export * from './content-types.js';
export * from './relationships.js';
export * from './shapes.js';
export * from './package.js';
export * from './part-store.js';
export * from './media.js';

/** OPC 파트 이름 규약. */
export const OPC_CONTENT_TYPES_PART = '[Content_Types].xml' as const;
