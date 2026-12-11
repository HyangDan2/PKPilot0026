import type { Workbook } from './model.js';

/**
 * 바이너리 경계 — 파일 경로·DOM·Node `fs`에 의존하지 않는다.
 *
 * 모든 리더/라이터는 `Uint8Array`만 받고 `Uint8Array`만 돌려준다. 이 규약 덕분에
 * 브라우저(File/Blob → ArrayBuffer), Node(Buffer), Tauri WebView(IPC 바이트)가
 * 같은 계약을 공유한다.
 */
export interface XlsxCodec {
  read(bytes: Uint8Array): Promise<Workbook>;
  write(workbook: Workbook): Promise<Uint8Array>;
}

/** 코드크가 지원하는 기능 수준 — 미지원 항목은 Gate별로 올린다. */
export interface CodecCapabilities {
  readonly name: string;
  readonly license: string;
  readonly formulas: boolean;
  readonly cachedFormulaResults: boolean;
  readonly numberFormats: boolean;
  readonly fillsAndFonts: boolean;
  readonly merges: boolean;
  readonly frozenPanes: boolean;
  readonly columnWidths: boolean;
  readonly charts: boolean;
  readonly conditionalFormatting: boolean;
  readonly images: boolean;
  readonly browserRuntime: 'bundle' | 'node-only' | 'wasm';
}
