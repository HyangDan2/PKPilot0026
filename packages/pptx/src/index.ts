/**
 * `@pkpilot0026/pptx` — PPTX 엔진 (WO-0000A)
 *
 * ```ts
 * import { PptxDocument } from '@pkpilot0026/pptx';
 *
 * const doc = PptxDocument.open(bytes);            // 열기(구조 검증 포함)
 * const result = doc.setText({                      // 지정 런만 편집
 *   slideIndex: 1, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'Hello',
 * });
 * const out = await doc.export();                    // 변경 없으면 원본 바이트 그대로
 * ```
 *
 * 생성은 별도 엔트리다: `@pkpilot0026/pptx/create` → `createPptx()`.
 *
 * 순수 TypeScript: DOM · Node.js `fs` 비의존(`Uint8Array` 기반).
 */

export * from './document.js';
export * from './engine.js';
export * from './inventory.js';
export * from './schemas.js';
export * from './manifest.js';
