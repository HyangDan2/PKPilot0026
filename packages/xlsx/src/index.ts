/**
 * `@pkpilot0026/xlsx` — XLSX 문서 모델 (순수 TypeScript)
 *
 * 브라우저·Node·Tauri WebView가 공유하는 타입과 순수 함수만 내보낸다.
 * 실제 `.xlsx` 바이트 입출력은 드라이버가 맡는다:
 *
 * ```ts
 * const codec = await loadExcelJsCodec();       // '@pkpilot0026/xlsx/exceljs'
 * const workbook = await codec.read(bytes);    // Uint8Array → 모델
 * const out = await codec.write(workbook);     // 모델 → Uint8Array
 * ```
 */
export * from './model.js';
export * from './address.js';
export * from './csv.js';
export * from './verify.js';
export type { XlsxCodec, CodecCapabilities } from './codec.js';

// 브라우저 실행 엔진(순수 TS + fflate/fast-xml-parser) — 작업 브랜치 WO-0001B
export * from './browser/index.js';
