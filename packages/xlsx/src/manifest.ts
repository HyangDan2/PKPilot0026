/**
 * XLSX 함수 스키마 manifest — R1.1 통합 (정본 = `@pkpilot0026/core`).
 *
 * Contract v1.1.0부터 XLSX 함수 manifest·검증기의 정본은 Pickle A의
 * `@pkpilot0026/core#XLSX_MANIFEST` / `validateXlsxManifest()`다. `packages/xlsx`는 그 정본을
 * 그대로 재노출해 실행 스키마(`./schemas.ts`, 같은 contracts 정본을 쓴다)와 manifest가
 * 어긋나지 않게 한다 — 손으로 다시 만들지 않는다.
 */
export {
  XLSX_MANIFEST_SOURCE,
  XLSX_MANIFEST,
  validateXlsxManifest,
} from '@pkpilot0026/core';
