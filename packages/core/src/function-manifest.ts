/**
 * Function Schema Export — WO-0005A A504.
 *
 * 함수 카탈로그(`FunctionRegistryEntry`)와 엔진이 실제로 검증에 쓰는 입력 스키마를 합쳐
 * **기계 가독 manifest**를 만든다. 손으로 쓴 스키마 문서가 아니라 코드에서 생성되는
 * 산출물이므로, 스키마와 엔진이 어긋나면 `validateFormatManifest`가 잡는다.
 *
 * manifest는 다음을 싣는다:
 *  - 함수 정체성(id·version·namespace·표시명)
 *  - 입력 JSON Schema(id + 스키마 + materialized 여부)
 *  - 출력 스키마(`ExecutionResult` 봉투, 값 스키마가 있으면 그 값)
 *  - 오류 코드와 그 정의(복구 가능성·문서 무변경)
 *  - 보존 등급·생성 여부·증거 파일
 *
 * 결정론: 함수는 카탈로그 순서, 키는 고정, digest는 자기 자신을 뺀 정규 JSON의 sha256.
 */

import {
  COMMON_ERROR_CODES,
  isErrorCode,
  type DocumentFormat,
  type FormatFunctionManifest,
  type FormatManifestSource,
  type JsonSchema,
  type ManifestFunctionEntry,
  type ManifestSchemaRef,
  type ManifestValidation,
  type ManifestViolation,
} from '@pkpilot0026/contracts';

import { digestJson } from './canonical.js';

/** manifest JSON이 따르는 메타 스키마 — 문서·도구가 이 문자열로 판별한다. */
export type { FormatManifestSource } from '@pkpilot0026/contracts';

export const MANIFEST_SCHEMA_URL = 'https://hd2lab.dev/schemas/office-function-manifest-1.0.json';
export const MANIFEST_VERSION = '1.0' as const;

/**
 * "어떤 값이든"을 명시적으로 쓴 스키마. 빈 `{}`는 계약 검증기에서 통과하지만, manifest에서는
 * 타입을 명시해 소비자(에이전트·코드 생성기)가 무엇을 받는지 알 수 있게 한다.
 */
export const ANY_VALUE_SCHEMA: JsonSchema = {
  oneOf: [
    { type: 'null' },
    { type: 'boolean' },
    { type: 'number' },
    { type: 'string' },
    { type: 'array' },
    { type: 'object', additionalProperties: true },
  ],
};

/** `ExecutionResult` 봉투 스키마 — 값 스키마를 모르는 함수도 이 모양은 보장한다. */
export function executionEnvelopeSchema(valueSchema?: JsonSchema): JsonSchema {
  return {
    type: 'object',
    title: 'ExecutionResult',
    description: '모든 계약 함수의 실행 봉투. 성공·실패 모두 같은 meta를 갖는다.',
    required: ['ok', 'meta'],
    properties: {
      ok: { type: 'boolean' },
      value: valueSchema ?? ANY_VALUE_SCHEMA,
      error: {
        type: 'object',
        required: ['code', 'message', 'recoverable'],
        properties: {
          code: { type: 'string', enum: COMMON_ERROR_CODES.map((definition) => definition.code) },
          message: { type: 'string' },
          partName: { type: 'string' },
          recoverable: { type: 'boolean' },
          details: { type: 'object', additionalProperties: true },
        },
      },
      meta: {
        type: 'object',
        required: ['functionId', 'functionVersion', 'documentType', 'revisionBefore', 'revisionAfter', 'changedParts'],
        properties: {
          functionId: { type: 'string' },
          functionVersion: { type: 'string' },
          documentType: { type: 'string', enum: ['pptx', 'docx', 'xlsx'] },
          revisionBefore: { type: 'string' },
          revisionAfter: { type: 'string' },
          bytesBefore: { type: 'integer', minimum: 0 },
          bytesAfter: { type: 'integer', minimum: 0 },
          changedParts: { type: 'array', items: { type: 'string' } },
          unsupported: { type: 'array', items: { type: 'object', additionalProperties: true } },
        },
      },
    },
  };
}

/**
 * 생성 함수의 출력 — 바이트는 JSON으로 실을 수 없으므로 **전송 형태**(base64)를 계약으로
 * 고정한다. CLI·MCP·Workbench가 같은 모양을 쓴다.
 */
export function documentBytesSchema(format: DocumentFormat): JsonSchema {
  return {
    type: 'object',
    title: 'CreatedDocumentBytes',
    required: ['bytes', 'byteLength', 'sha256'],
    properties: {
      format: { type: 'string', const: format },
      bytes: { type: 'string', description: 'base64 인코딩한 OOXML 패키지' },
      byteLength: { type: 'integer', minimum: 0 },
      sha256: { type: 'string', pattern: '^[0-9a-f]{64}$' },
    },
  };
}

function schemaRef(schemaId: string, schema: JsonSchema | undefined, fallback: JsonSchema): ManifestSchemaRef {
  return schema ? { schemaId, schema, materialized: true } : { schemaId, schema: fallback, materialized: false };
}

/** 카탈로그 + 스키마 → 포맷 manifest. 순수 함수(같은 입력이면 같은 digest). */
export function buildFormatManifest(source: FormatManifestSource): FormatFunctionManifest {
  const functions: ManifestFunctionEntry[] = source.catalog.map((entry) => {
    const input = schemaRef(
      entry.inputSchemaId,
      source.inputSchemas[entry.inputSchemaId],
      { type: 'object', title: 'UnresolvedInputSchema' },
    );
    const valueSchema = source.outputSchemas?.[entry.outputSchemaId];
    const creates = entry.creates;
    const output: ManifestSchemaRef = creates
      ? {
          schemaId: entry.outputSchemaId,
          schema: documentBytesSchema(source.format),
          materialized: true,
        }
      : {
          schemaId: entry.outputSchemaId,
          schema: executionEnvelopeSchema(valueSchema),
          materialized: valueSchema !== undefined,
        };
    return {
      functionId: entry.identity.functionId,
      version: entry.identity.version,
      namespace: entry.identity.namespace,
      displayName: entry.identity.displayName,
      documentFormats: [...entry.documentFormats],
      input,
      output,
      outputKind: creates ? 'document-bytes' : 'execution-result',
      errorCodes: [...entry.errorCodes],
      errorDefinitions: entry.errorCodes.map((code) => {
        const definition = COMMON_ERROR_CODES.find((candidate) => candidate.code === code);
        if (!definition) throw new Error(`${entry.identity.functionId}: 정의되지 않은 오류 코드 ${code}`);
        return { ...definition };
      }),
      preservation: entry.preservation,
      creates,
      idempotent: null,
      evidence: [...entry.evidence],
    };
  });

  const manifest: Omit<FormatFunctionManifest, 'digest'> = {
    $schema: MANIFEST_SCHEMA_URL,
    manifestVersion: MANIFEST_VERSION,
    contractVersion: source.contractVersion,
    format: source.format,
    generatedBy: '@pkpilot0026/core#buildFormatManifest',
    functions,
    functionIds: functions.map((entry) => entry.functionId),
  };
  return { ...manifest, digest: manifestDigest(manifest) };
}

/** manifest digest — `digest` 필드를 뺀 정규 JSON의 sha256. */
export function manifestDigest(manifest: Omit<FormatFunctionManifest, 'digest'> | FormatFunctionManifest): string {
  const { digest: _digest, ...rest } = manifest as FormatFunctionManifest;
  void _digest;
  return digestJson(rest);
}

function walkSchema(schema: JsonSchema, path: string, out: ManifestViolation[]): void {
  if (schema === null || typeof schema !== 'object') {
    out.push({ path, message: '스키마가 객체가 아니다' });
    return;
  }
  const typed = schema.type !== undefined || schema.oneOf !== undefined || schema.const !== undefined || schema.enum !== undefined;
  if (!typed) {
    out.push({ path, message: 'type/oneOf/const/enum 중 하나가 필요하다(계약 검증기 규칙)' });
  }
  // `{ type: 'object' }`(자유 형식 객체)는 계약 검증기에서 "아무 객체"로 통과한다.
  // template.fill의 값 맵·중첩 request처럼 pass-through 페이로드가 그렇다 — 타입만 있으면
  // 소비자에게 의미가 전달되므로 위반으로 보지 않는다.
  for (const [key, child] of Object.entries(schema.properties ?? {})) {
    walkSchema(child, `${path}.properties.${key}`, out);
  }
  if (schema.items) walkSchema(schema.items, `${path}.items`, out);
  for (const [index, child] of (schema.oneOf ?? []).entries()) {
    walkSchema(child, `${path}.oneOf[${index}]`, out);
  }
  if (schema.additionalProperties && typeof schema.additionalProperties === 'object') {
    walkSchema(schema.additionalProperties, `${path}.additionalProperties`, out);
  }
  if (schema.required && schema.properties) {
    for (const key of schema.required) {
      if (!(key in schema.properties)) {
        out.push({ path: `${path}.required.${key}`, message: 'required에 있지만 properties에 없는 키' });
      }
    }
  }
}

/**
 * manifest 검증 — 생성 입력과 대조해 누락·불일치를 찾는다.
 * Gate A5의 "Function Schema Export PASS"는 이 함수가 `ok:true`일 때만 성립한다.
 */
export function validateFormatManifest(
  manifest: FormatFunctionManifest,
  source: FormatManifestSource,
): ManifestValidation {
  const violations: ManifestViolation[] = [];
  const byId = new Map<string, ManifestFunctionEntry>();
  for (const entry of manifest.functions) {
    if (byId.has(entry.functionId)) {
      violations.push({ path: `functions.${entry.functionId}`, message: '중복 함수 id' });
    }
    byId.set(entry.functionId, entry);
  }

  const catalogIds = source.catalog.map((entry) => entry.identity.functionId);
  for (const id of catalogIds) {
    if (!byId.has(id)) violations.push({ path: `functions.${id}`, message: '카탈로그 함수가 manifest에 없다' });
  }
  for (const id of byId.keys()) {
    if (!catalogIds.includes(id)) {
      violations.push({ path: `functions.${id}`, message: '카탈로그에 없는 함수가 manifest에 있다' });
    }
  }
  if (manifest.contractVersion !== source.contractVersion) {
    violations.push({
      path: 'contractVersion',
      message: `manifest ${manifest.contractVersion} ≠ 계약 ${source.contractVersion}`,
    });
  }
  if (manifest.format !== source.format) {
    violations.push({ path: 'format', message: `manifest ${manifest.format} ≠ 소스 ${source.format}` });
  }

  for (const entry of manifest.functions) {
    const at = `functions.${entry.functionId}`;
    if (!entry.functionId.startsWith(`${source.format}.`)) {
      violations.push({ path: at, message: `함수 id가 ${source.format}. 으로 시작하지 않는다` });
    }
    if (entry.documentFormats.length === 0) {
      violations.push({ path: `${at}.documentFormats`, message: '포맷 목록이 비었다' });
    }
    if (!entry.input.materialized) {
      violations.push({ path: `${at}.input`, message: '입력 스키마가 물질화되지 않았다(스키마 없이 노출 금지)' });
    }
    if (entry.input.schemaId.length === 0) {
      violations.push({ path: `${at}.input.schemaId`, message: '입력 스키마 id가 비었다' });
    }
    walkSchema(entry.input.schema, `${at}.input.schema`, violations);
    walkSchema(entry.output.schema, `${at}.output.schema`, violations);
    if (entry.creates !== (entry.outputKind === 'document-bytes')) {
      violations.push({ path: `${at}.outputKind`, message: 'creates와 outputKind가 어긋난다' });
    }
    if (entry.errorCodes.length === 0) {
      violations.push({ path: `${at}.errorCodes`, message: '오류 코드가 비었다' });
    }
    for (const code of entry.errorCodes) {
      if (!isErrorCode(code)) violations.push({ path: `${at}.errorCodes`, message: `알 수 없는 오류 코드 ${code}` });
      if (!entry.errorDefinitions.some((definition) => definition.code === code)) {
        violations.push({ path: `${at}.errorDefinitions`, message: `${code} 정의가 없다` });
      }
    }
    if (entry.evidence.length === 0) {
      violations.push({ path: `${at}.evidence`, message: '증거 파일이 없다' });
    }
  }

  const expectedDigest = manifestDigest(manifest);
  if (manifest.digest !== expectedDigest) {
    violations.push({ path: 'digest', message: `digest 불일치 (${manifest.digest} ≠ ${expectedDigest})` });
  }
  const functionIds = manifest.functions.map((entry) => entry.functionId);
  if (canonicalList(manifest.functionIds) !== canonicalList(functionIds)) {
    violations.push({ path: 'functionIds', message: 'functions와 functionIds 순서·내용이 다르다' });
  }

  return { ok: violations.length === 0, violations };
}

function canonicalList(values: readonly string[]): string {
  return values.join('\u0000');
}

/** manifest에서 함수 하나 찾기 — CLI `schema <id>`·Agent 도구 생성용. */
export function manifestFunction(manifest: FormatFunctionManifest, functionId: string): ManifestFunctionEntry | null {
  return manifest.functions.find((entry) => entry.functionId === functionId) ?? null;
}

/** 여러 포맷 manifest를 하나의 JSON 문서로 — 포맷별 `digest` 유지. */
export function combineManifests(
  manifests: readonly FormatFunctionManifest[],
): { contractVersion: string; formats: Record<string, { digest: string; count: number }>; documents: FormatFunctionManifest[] } {
  const documents = [...manifests].sort((a, b) => (a.format < b.format ? -1 : 1));
  return {
    contractVersion: documents[0]?.contractVersion ?? '0.0.0',
    formats: Object.fromEntries(
      documents.map((document) => [document.format, { digest: document.digest, count: document.functions.length }]),
    ),
    documents,
  };
}
