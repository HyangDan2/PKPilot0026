/**
 * XLSX 함수 스키마 manifest — R1.1 B (공동 확인 §1.1).
 *
 * PPTX/DOCX와 같은 `buildFormatManifest`(packages/core)를 재사용한다. 카탈로그
 * `XLSX_FUNCTIONS`(20)와 입력/출력 스키마 레지스트리에서 자동 생성하므로 손으로 유지하지 않는다.
 */
import { CONTRACT_VERSION, type FormatFunctionManifest, type ManifestValidation } from '@pkpilot0026/contracts';
import { buildFormatManifest, validateFormatManifest, type FormatManifestSource } from '@pkpilot0026/core';

import { XLSX_FUNCTIONS, XLSX_INPUT_SCHEMAS, XLSX_OUTPUT_SCHEMAS } from './schemas.js';

export const XLSX_MANIFEST_SOURCE: FormatManifestSource = {
  format: 'xlsx',
  contractVersion: CONTRACT_VERSION,
  catalog: XLSX_FUNCTIONS,
  inputSchemas: XLSX_INPUT_SCHEMAS,
  outputSchemas: XLSX_OUTPUT_SCHEMAS,
};

export const XLSX_MANIFEST: FormatFunctionManifest = buildFormatManifest(XLSX_MANIFEST_SOURCE);

export function validateXlsxManifest(manifest: FormatFunctionManifest = XLSX_MANIFEST): ManifestValidation {
  return validateFormatManifest(manifest, XLSX_MANIFEST_SOURCE);
}
