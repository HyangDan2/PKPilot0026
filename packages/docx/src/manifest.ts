/**
 * DOCX 함수 스키마 manifest — WO-0005A A504.
 *
 * 카탈로그(`DOCX_FUNCTIONS`)와 입력/출력 스키마 레지스트리에서 자동 생성한다.
 */

import { CONTRACT_VERSION, type FormatFunctionManifest, type ManifestValidation } from '@pkpilot0026/contracts';
import { buildFormatManifest, validateFormatManifest, type FormatManifestSource } from '@pkpilot0026/core';

import { DOCX_FUNCTIONS, DOCX_INPUT_SCHEMAS, DOCX_OUTPUT_SCHEMAS } from './schemas.js';

export const DOCX_MANIFEST_SOURCE: FormatManifestSource = {
  format: 'docx',
  contractVersion: CONTRACT_VERSION,
  catalog: DOCX_FUNCTIONS,
  inputSchemas: DOCX_INPUT_SCHEMAS,
  outputSchemas: DOCX_OUTPUT_SCHEMAS,
};

export const DOCX_MANIFEST: FormatFunctionManifest = buildFormatManifest(DOCX_MANIFEST_SOURCE);

export function validateDocxManifest(manifest: FormatFunctionManifest = DOCX_MANIFEST): ManifestValidation {
  return validateFormatManifest(manifest, DOCX_MANIFEST_SOURCE);
}
