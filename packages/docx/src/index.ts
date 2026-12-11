/**
 * `@pkpilot0026/docx` — DOCX 엔진 (WO-0000A)
 *
 * ```ts
 * import { DocxDocument } from '@pkpilot0026/docx';
 *
 * const doc = DocxDocument.open(bytes);
 * const result = doc.setText({ kind: 'paragraph', paragraphIndex: 2, runIndex: 1, text: '수정' });
 * const out = await doc.export();     // 변경 없으면 원본 바이트 그대로
 * ```
 *
 * 생성은 별도 엔트리다: `@pkpilot0026/docx/create` → `createDocx()`.
 *
 * 순수 TypeScript: DOM · Node.js `fs` 비의존(`Uint8Array` 기반).
 */

export * from './document.js';
export * from './engine.js';
export * from './schemas.js';
export * from './manifest.js';
