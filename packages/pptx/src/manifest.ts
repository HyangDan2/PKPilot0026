/**
 * PPTX 함수 스키마 manifest — WO-0005A A504.
 *
 * 카탈로그(`PPTX_FUNCTIONS`)와 입력/출력 스키마 레지스트리에서 **자동 생성**한다.
 * 별도 manifest 파일을 손으로 유지하지 않으므로, 함수를 추가하면 manifest도 같이 바뀐다.
 * `validatePptxManifest()`가 카탈로그·스키마 정합성을 검사한다.
 */

import { CONTRACT_VERSION, type FormatFunctionManifest, type ManifestValidation } from '@pkpilot0026/contracts';
import { buildFormatManifest, validateFormatManifest, type FormatManifestSource } from '@pkpilot0026/core';

import { PPTX_FUNCTIONS, PPTX_INPUT_SCHEMAS, PPTX_OUTPUT_SCHEMAS } from './schemas.js';

export const PPTX_MANIFEST_SOURCE: FormatManifestSource = {
  format: 'pptx',
  contractVersion: CONTRACT_VERSION,
  catalog: PPTX_FUNCTIONS,
  inputSchemas: PPTX_INPUT_SCHEMAS,
  outputSchemas: PPTX_OUTPUT_SCHEMAS,
};

export const PPTX_MANIFEST: FormatFunctionManifest = buildFormatManifest(PPTX_MANIFEST_SOURCE);

export function validatePptxManifest(manifest: FormatFunctionManifest = PPTX_MANIFEST): ManifestValidation {
  return validateFormatManifest(manifest, PPTX_MANIFEST_SOURCE);
}
