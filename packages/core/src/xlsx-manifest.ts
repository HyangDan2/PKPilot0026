/**
 * XLSX 함수 스키마 manifest — Contract v1.1.0(승인 `#issuecomment-7887858525`).
 *
 * 카탈로그·스키마 정본은 `@pkpilot0026/contracts`의 `XLSX_FUNCTIONS`·`XLSX_INPUT_SCHEMAS`·
 * `XLSX_OUTPUT_SCHEMAS`(틀)이고, 이 파일은 그것을 `buildFormatManifest`(기존 함수, 변경 없음)로
 * 묶어 `XLSX_MANIFEST`를 만든다. B 소유 `packages/xlsx`의 실행 구현이 이 스키마 ID를 그대로
 * 연결한다(engin 표면·카탈로그·manifest가 같은 출처를 본다).
 */

import {
  CONTRACT_VERSION,
  XLSX_FUNCTIONS,
  XLSX_INPUT_SCHEMAS,
  XLSX_OUTPUT_SCHEMAS,
  type FormatFunctionManifest,
  type FormatManifestSource,
  type ManifestValidation,
} from '@pkpilot0026/contracts';

import { buildFormatManifest, validateFormatManifest } from './function-manifest.js';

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
