/**
 * R2.0 Office MCP Module — 도구 단일 정본 레지스트리.
 *
 * 여기 **한 곳**이 도구 이름 · 결과 타입(스키마) · 오류 · 버전 · 효과 분류를 소유한다.
 *  - 엔진 도구 118개: `@pkpilot0026/mcp-adapter`의 `createAgentTools(manifests)`가 만든
 *    기술자를 그대로 재사용한다(자체 도구 정의·중복 엔진 없음).
 *  - 생명주기 도구 6개: workspace/파일 등록, 세션 바인딩, 저장·재개방에 필요한 최소 도구.
 *  - 도구 이름은 frozen `MCPilot0001` 정책 `^[a-zA-Z0-9_-]{1,64}$` 때문에 점(`.`)을 쓸 수
 *    없다. 그래서 **기계적 단일 투영** `functionId.replaceAll('.', '_')`만 적용한다
 *    (예: `pptx.text.set` → `pptx_text_set`). 함수 id는 description·결과 `meta.functionId`·
 *    기술자의 `functionId`에 그대로 남는다. 예외·별칭·중복 도구 없음.
 */

import { createAgentTools, type AgentToolDescriptor } from '@pkpilot0026/mcp-adapter';
import {
  digestJson,
  XLSX_MANIFEST,
} from '@pkpilot0026/core';
import type {
  DocumentFormat,
  FormatFunctionManifest,
  JsonSchema,
  ManifestFunctionEntry,
  PreservationGrade,
} from '@pkpilot0026/contracts';
import { DOCX_MANIFEST } from '@pkpilot0026/docx';
import { PPTX_MANIFEST } from '@pkpilot0026/pptx';

import { defaultPermissionFor, classifyEngineEffect } from './policy.js';
import { OFFICE_ERROR_DEFINITIONS } from './errors.js';
import type { OfficeEffect, OfficePermission } from './types.js';

/* ------------------------------------------------------------------------- */
/* 버전 · 식별자                                                              */
/* ------------------------------------------------------------------------- */

/** 이 레지스트리가 생성하는 도구 manifest 묶음의 버전. */
export const OFFICE_MCP_TOOL_MANIFEST_VERSION = '1.0.0' as const;
/** MCPilot0001 Module id 패턴(`^[a-z0-9][a-z0-9_-]{1,31}$`)을 만족한다. */
export const OFFICE_MCP_MODULE_ID = 'office' as const;
export const OFFICE_MCP_MODULE_NAME = 'Office Standalone' as const;
/** R2.0 Office Module 버전(semver). 엔진 계약 v1.3.0 위에 얹는다. */
export const OFFICE_MCP_MODULE_VERSION = '2.0.0' as const;

/** frozen `MCPilot0001` `@mcpilot/contracts` TOOL_NAME_PATTERN과 같은 값. */
export const MCPILOT_TOOL_NAME_PATTERN = /^[a-zA-Z0-9_-]{1,64}$/;

export const DEFAULT_OFFICE_MANIFESTS: readonly FormatFunctionManifest[] = [
  PPTX_MANIFEST,
  DOCX_MANIFEST,
  XLSX_MANIFEST,
];

/** 도구 이름 단일 투영 규칙 — 점을 밑줄로 바꾸는 것 외에는 없다. */
export function toOfficeToolName(functionId: string): string {
  return functionId.replaceAll('.', '_');
}

/* ------------------------------------------------------------------------- */
/* 레지스트리 항목 타입                                                        */
/* ------------------------------------------------------------------------- */

export interface OfficeToolManifestEntry {
  /** MCP 도구 이름(`^[a-zA-Z0-9_-]{1,64}$`). */
  readonly name: string;
  /** 엔진 함수 id 정본. 생명주기 도구는 `null`. */
  readonly functionId: string | null;
  /** 도구 manifest 버전(모듈/레지스트리). */
  readonly toolManifestVersion: string;
  /** 엔진 함수 자체 버전(manifest `version`). 생명주기 도구는 `null`. */
  readonly functionVersion: string | null;
  readonly kind: 'engine' | 'lifecycle';
  readonly format: DocumentFormat | 'all';
  readonly title: { ko: string; en: string };
  readonly description: string;
  readonly effect: OfficeEffect;
  readonly defaultPermission: OfficePermission;
  readonly destructive: boolean;
  readonly readOnly: boolean;
  readonly idempotent: boolean | null;
  readonly creates: boolean;
  readonly preservation: PreservationGrade | null;
  readonly errorCodes: readonly string[];
  readonly inputSchema: JsonSchema;
  readonly outputSchema: JsonSchema;
  readonly inputSchemaDigest: string;
  readonly outputSchemaDigest: string;
  readonly sourceSchemaId: string | null;
  /** 엔진 도구가 documentId를 요구하는가(새 문서 바이트를 내는 create 2종은 false). */
  readonly requiresDocument: boolean;
}

/* ------------------------------------------------------------------------- */
/* 공통 스키마 조각                                                            */
/* ------------------------------------------------------------------------- */

const DOCUMENT_ID_SCHEMA: JsonSchema = {
  type: 'string',
  minLength: 1,
  maxLength: 200,
  description: 'office_document_open 또는 office_document_create가 돌려준 문서 ID(같은 MCP 세션에 바인딩).',
};

const EXPECTED_REVISION_SCHEMA: JsonSchema = {
  type: 'string',
  minLength: 1,
  maxLength: 200,
  description: '낙관적 잠금. mutation/delete 도구는 필수, 현재 revision과 다르면 STALE_REVISION(documentUnchanged=true).',
};

const DOCUMENT_INFO_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'OfficeDocumentInfo',
  additionalProperties: false,
  required: [
    'documentId',
    'fileRef',
    'workspaceId',
    'path',
    'format',
    'revision',
    'originalDigest',
    'savedDigest',
    'byteLength',
    'dirty',
  ],
  properties: {
    documentId: { type: 'string' },
    fileRef: { type: 'string', description: 'office://<workspaceId>/<relativePath> 형식의 파일 참조' },
    workspaceId: { type: 'string' },
    path: { type: 'string', description: 'workspace 루트 기준 상대 경로' },
    format: { type: 'string', enum: ['pptx', 'docx', 'xlsx'] },
    revision: { type: 'string', description: 'sha256:<12hex>:<byteLength>' },
    originalDigest: { type: 'string', pattern: '^[0-9a-f]{64}$', description: '열기/생성 시점 원본 바이트 sha256' },
    savedDigest: { type: 'string', pattern: '^[0-9a-f]{64}$', description: '마지막 열기/저장 시점 디스크 바이트 sha256' },
    byteLength: { type: 'integer', minimum: 0 },
    dirty: { type: 'boolean', description: '마지막 저장/열기 이후 세션 문서가 바뀌었는가' },
  },
};

const VALIDATION_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'OfficeDocumentValidation',
  additionalProperties: false,
  required: ['ok', 'errors', 'warnings'],
  properties: {
    ok: { type: 'boolean' },
    errors: { type: 'array', items: { type: 'string' } },
    warnings: { type: 'array', items: { type: 'string' } },
  },
};

const WORKSPACE_ID_SCHEMA: JsonSchema = {
  type: 'string',
  minLength: 1,
  maxLength: 64,
  description: 'host가 모듈 생성 시 허용 목록에 등록한 workspace id.',
};

const RELATIVE_PATH_SCHEMA: JsonSchema = {
  type: 'string',
  minLength: 1,
  maxLength: 1024,
  description: '허용 workspace 루트 기준 상대 경로(`/` 구분, `..`·절대 경로·심볼릭 링크 불가).',
};

const XLSX_SCALAR_SCHEMA: JsonSchema = {
  oneOf: [{ type: 'string' }, { type: 'number' }, { type: 'boolean' }, { type: 'null' }],
};

const XLSX_FORMULA_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxCellFormula',
  additionalProperties: false,
  required: ['formula'],
  properties: {
    formula: { type: 'string', minLength: 1, maxLength: 1024 },
    result: XLSX_SCALAR_SCHEMA,
  },
};

const XLSX_CELL_VALUE_SCHEMA: JsonSchema = {
  oneOf: [{ type: 'string' }, { type: 'number' }, { type: 'boolean' }, { type: 'null' }, XLSX_FORMULA_SCHEMA],
};

const XLSX_CELL_STYLE_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxCellStyle',
  additionalProperties: false,
  properties: {
    bold: { type: 'boolean' },
    italic: { type: 'boolean' },
    underline: { type: 'boolean' },
    color: { type: 'string', pattern: '^#[0-9A-Fa-f]{6}$' },
    fill: { type: 'string', pattern: '^#[0-9A-Fa-f]{6}$' },
    numFmt: { type: 'string', maxLength: 128 },
    align: { type: 'string', enum: ['left', 'center', 'right'] },
    fontFamily: { type: 'string', maxLength: 64 },
    fontSizePt: { type: 'number', minimum: 1, maximum: 409 },
    border: { type: 'object', additionalProperties: true },
  },
};

const XLSX_CELL_SCHEMA: JsonSchema = {
  oneOf: [
    { type: 'string' },
    { type: 'number' },
    { type: 'boolean' },
    { type: 'null' },
    {
      type: 'object',
      title: 'XlsxCellInput',
      additionalProperties: false,
      required: ['value'],
      properties: {
        value: XLSX_CELL_VALUE_SCHEMA,
        style: XLSX_CELL_STYLE_SCHEMA,
        note: { type: 'string', maxLength: 4000 },
      },
    },
  ],
};

/**
 * XLSX 새 문서 생성 스펙 — 기존 `createWorkbook` 모델(`@pkpilot0026/xlsx`)의 부분집합.
 * 엔진 함수 스키마가 아니라 모듈 생명주기 도구(`office_document_create`) 전용 스키마이며,
 * 생성은 기존 `createWorkbook` + `writeXlsxBrowser` 경로만 쓴다(별도 엔진 없음).
 */
export const XLSX_CREATE_SPEC_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxCreateSpec',
  additionalProperties: false,
  properties: {
    meta: {
      type: 'object',
      additionalProperties: false,
      properties: {
        title: { type: 'string', maxLength: 200 },
        creator: { type: 'string', maxLength: 200 },
        createdAt: { type: 'string', maxLength: 40 },
        generator: { type: 'string', maxLength: 200 },
      },
    },
    sheets: {
      type: 'array',
      minItems: 1,
      maxItems: 100,
      items: {
        type: 'object',
        additionalProperties: false,
        required: ['name'],
        properties: {
          name: { type: 'string', minLength: 1, maxLength: 31 },
          rows: {
            type: 'array',
            maxItems: 10000,
            items: { type: 'array', maxItems: 1000, items: XLSX_CELL_SCHEMA },
          },
          merges: { type: 'array', maxItems: 1000, items: { type: 'string', pattern: '^[A-Za-z]{1,3}[1-9][0-9]{0,6}(:[A-Za-z]{1,3}[1-9][0-9]{0,6})?$' } },
          frozen: {
            type: 'object',
            additionalProperties: false,
            required: ['rows', 'columns'],
            properties: {
              rows: { type: 'integer', minimum: 0, maximum: 10000 },
              columns: { type: 'integer', minimum: 0, maximum: 1000 },
            },
          },
          tabColor: { type: 'string', pattern: '^#[0-9A-Fa-f]{6}$' },
        },
      },
    },
  },
};

/* ------------------------------------------------------------------------- */
/* 생명주기 도구 6개                                                            */
/* ------------------------------------------------------------------------- */

const LIFECYCLE_COMMON_ERRORS = [
  'PERMISSION_DENIED',
  'APPROVAL_REQUIRED',
  'WORKSPACE_NOT_FOUND',
  'PATH_OUTSIDE_WORKSPACE',
  'FILE_NOT_FOUND',
  'FILE_EXISTS',
  'UNSUPPORTED_FORMAT',
  'DOCUMENT_NOT_FOUND',
  'DOCUMENT_EXISTS',
  'SESSION_MISMATCH',
  'REVISION_REQUIRED',
  'STALE_REVISION',
  'EXTERNAL_MODIFICATION',
  'SAVE_FAILED',
  'TOOL_CANCELLED',
  'LIMIT_EXCEEDED',
  'INTERNAL',
] as const;

interface LifecycleManifestSource {
  name: string;
  title: { ko: string; en: string };
  description: string;
  effect: OfficeEffect;
  destructive: boolean;
  readOnly: boolean;
  idempotent: boolean | null;
  creates: boolean;
  errorCodes: readonly string[];
  inputSchema: JsonSchema;
  outputSchema: JsonSchema;
}

const LIFECYCLE_SOURCES: readonly LifecycleManifestSource[] = [
  {
    name: 'office_document_open',
    title: { ko: '문서 열기', en: 'Open document' },
    description:
      '허용 workspace의 기존 PPTX/DOCX/XLSX 파일을 열어 세션에 documentId로 바인딩한다. 원본 sha256(digest)과 revision을'
      + ' 기록하고 이후 조회/편집/저장 도구가 이 documentId를 쓴다. 파일 쓰기 없음 — 조회(allow).',
    effect: 'read',
    destructive: false,
    readOnly: true,
    idempotent: false,
    creates: false,
    errorCodes: LIFECYCLE_COMMON_ERRORS,
    inputSchema: {
      type: 'object',
      title: 'OfficeDocumentOpenInput',
      additionalProperties: false,
      required: ['workspaceId', 'path'],
      properties: {
        workspaceId: WORKSPACE_ID_SCHEMA,
        path: RELATIVE_PATH_SCHEMA,
        documentId: { type: 'string', minLength: 1, maxLength: 200, description: '생략하면 모듈이 새 ID를 발급한다.' },
      },
    },
    outputSchema: {
      type: 'object',
      title: 'OfficeDocumentOpenOutput',
      additionalProperties: false,
      required: ['ok', 'document', 'validation'],
      properties: {
        ok: { type: 'boolean', const: true },
        document: DOCUMENT_INFO_SCHEMA,
        validation: VALIDATION_SCHEMA,
      },
    },
  },
  {
    name: 'office_document_create',
    title: { ko: '문서 생성', en: 'Create document' },
    description:
      '허용 workspace에 새 PPTX/DOCX/XLSX 파일을 생성해 세션에 바인딩한다. 생성은 기존 엔진 생성 경로'
      + '(createPptx·createDocx·createWorkbook+writeXlsxBrowser)만 쓴다. 이미 있는 경로는 덮어쓰지 않는다(FILE_EXISTS).'
      + ' 파일 쓰기 — ask(host 승인).',
    effect: 'create',
    destructive: false,
    readOnly: false,
    idempotent: false,
    creates: true,
    errorCodes: [...LIFECYCLE_COMMON_ERRORS, 'INVALID_REQUEST', 'UNSUPPORTED_VALUE'],
    inputSchema: {
      type: 'object',
      title: 'OfficeDocumentCreateInput',
      additionalProperties: false,
      required: ['workspaceId', 'path', 'format'],
      properties: {
        workspaceId: WORKSPACE_ID_SCHEMA,
        path: RELATIVE_PATH_SCHEMA,
        format: { type: 'string', enum: ['pptx', 'docx', 'xlsx'] },
        documentId: { type: 'string', minLength: 1, maxLength: 200 },
        spec: {
          type: 'object',
          description:
            '형식별 생성 스펙: pptx는 pptx.presentation.create 입력 스키마, docx는 docx.document.create 입력 스키마,'
            + ' xlsx는 { meta?, sheets:[{ name, rows, merges?, frozen?, tabColor? }] }. 생략하면 엔진 기본값.',
        },
      },
    },
    outputSchema: {
      type: 'object',
      title: 'OfficeDocumentCreateOutput',
      additionalProperties: false,
      required: ['ok', 'document', 'validation'],
      properties: {
        ok: { type: 'boolean', const: true },
        document: DOCUMENT_INFO_SCHEMA,
        validation: VALIDATION_SCHEMA,
      },
    },
  },
  {
    name: 'office_document_validate',
    title: { ko: '문서 검증', en: 'Validate document' },
    description:
      '열린 문서의 구조 검증(패키지 일관성·관계·파트) 결과와 현재 revision, 미지원 feature 목록을 돌려준다.'
      + ' 문서를 바꾸지 않는다 — 검증(allow).',
    effect: 'validate',
    destructive: false,
    readOnly: true,
    idempotent: true,
    creates: false,
    errorCodes: LIFECYCLE_COMMON_ERRORS,
    inputSchema: {
      type: 'object',
      title: 'OfficeDocumentValidateInput',
      additionalProperties: false,
      required: ['documentId'],
      properties: { documentId: DOCUMENT_ID_SCHEMA },
    },
    outputSchema: {
      type: 'object',
      title: 'OfficeDocumentValidateOutput',
      additionalProperties: false,
      required: ['ok', 'documentId', 'revision', 'validation', 'parts', 'objects', 'unsupported'],
      properties: {
        ok: { type: 'boolean', const: true },
        documentId: { type: 'string' },
        revision: { type: 'string' },
        validation: VALIDATION_SCHEMA,
        parts: { type: 'integer', minimum: 0 },
        objects: { type: 'integer', minimum: 0 },
        unsupported: { type: 'array', items: { type: 'string' } },
      },
    },
  },
  {
    name: 'office_document_save',
    title: { ko: '문서 저장', en: 'Save document' },
    description:
      '열린 문서의 현재 바이트를 바인딩된 workspace 파일에 저장한다. expectedRevision이 현재 revision과 같아야 하고,'
      + ' 디스크 파일 digest가 마지막 열기/저장 digest와 다르면 EXTERNAL_MODIFICATION으로 거부한다(덮어쓰기 금지).'
      + ' 임시 파일 + rename으로 원본을 보존한다. 파일 쓰기 — ask(host 승인).',
    effect: 'mutation',
    destructive: false,
    readOnly: false,
    idempotent: true,
    creates: false,
    errorCodes: [...LIFECYCLE_COMMON_ERRORS, 'INVALID_REQUEST'],
    inputSchema: {
      type: 'object',
      title: 'OfficeDocumentSaveInput',
      additionalProperties: false,
      required: ['documentId', 'expectedRevision'],
      properties: {
        documentId: DOCUMENT_ID_SCHEMA,
        expectedRevision: { ...EXPECTED_REVISION_SCHEMA, description: '저장 전 현재 문서 revision. 필수.' },
      },
    },
    outputSchema: {
      type: 'object',
      title: 'OfficeDocumentSaveOutput',
      additionalProperties: false,
      required: ['ok', 'saved'],
      properties: {
        ok: { type: 'boolean', const: true },
        saved: {
          type: 'object',
          additionalProperties: false,
          required: ['documentId', 'fileRef', 'workspaceId', 'path', 'format', 'revision', 'sha256', 'byteLength', 'previousDigest', 'noOp'],
          properties: {
            documentId: { type: 'string' },
            fileRef: { type: 'string' },
            workspaceId: { type: 'string' },
            path: { type: 'string' },
            format: { type: 'string', enum: ['pptx', 'docx', 'xlsx'] },
            revision: { type: 'string' },
            sha256: { type: 'string', pattern: '^[0-9a-f]{64}$' },
            byteLength: { type: 'integer', minimum: 0 },
            previousDigest: { type: 'string', pattern: '^[0-9a-f]{64}$' },
            noOp: { type: 'boolean', description: '문서가 바뀌지 않아 디스크 바이트가 이전과 같은가(no-op 보존)' },
          },
        },
      },
    },
  },
  {
    name: 'office_document_close',
    title: { ko: '문서 닫기', en: 'Close document' },
    description: '세션에서 문서 바인딩을 해제한다. 파일·문서 바이트는 바꾸지 않는다 — 세션 제어(allow).',
    effect: 'session',
    destructive: false,
    readOnly: true,
    idempotent: false,
    creates: false,
    errorCodes: LIFECYCLE_COMMON_ERRORS,
    inputSchema: {
      type: 'object',
      title: 'OfficeDocumentCloseInput',
      additionalProperties: false,
      required: ['documentId'],
      properties: { documentId: DOCUMENT_ID_SCHEMA },
    },
    outputSchema: {
      type: 'object',
      title: 'OfficeDocumentCloseOutput',
      additionalProperties: false,
      required: ['ok', 'documentId', 'closed'],
      properties: {
        ok: { type: 'boolean', const: true },
        documentId: { type: 'string' },
        closed: { type: 'boolean', const: true },
      },
    },
  },
  {
    name: 'office_document_list',
    title: { ko: '세션 문서 목록', en: 'List session documents' },
    description: '허용 workspace id 목록과 이 세션에 열려 있는 문서 요약(documentId·fileRef·revision·dirty)을 돌려준다 — 조회(allow).',
    effect: 'read',
    destructive: false,
    readOnly: true,
    idempotent: true,
    creates: false,
    errorCodes: ['TOOL_CANCELLED', 'INTERNAL'],
    inputSchema: {
      type: 'object',
      title: 'OfficeDocumentListInput',
      additionalProperties: false,
      properties: {},
    },
    outputSchema: {
      type: 'object',
      title: 'OfficeDocumentListOutput',
      additionalProperties: false,
      required: ['ok', 'workspaces', 'documents'],
      properties: {
        ok: { type: 'boolean', const: true },
        workspaces: {
          type: 'array',
          items: {
            type: 'object',
            additionalProperties: false,
            required: ['id'],
            properties: { id: { type: 'string' } },
          },
        },
        documents: {
          type: 'array',
          items: {
            type: 'object',
            additionalProperties: false,
            required: ['documentId', 'fileRef', 'workspaceId', 'path', 'format', 'revision', 'dirty'],
            properties: {
              documentId: { type: 'string' },
              fileRef: { type: 'string' },
              workspaceId: { type: 'string' },
              path: { type: 'string' },
              format: { type: 'string', enum: ['pptx', 'docx', 'xlsx'] },
              revision: { type: 'string' },
              dirty: { type: 'boolean' },
            },
          },
        },
      },
    },
  },
];

/* ------------------------------------------------------------------------- */
/* 입력 봉투 · 레지스트리 생성                                                 */
/* ------------------------------------------------------------------------- */

function schemaDigest(schema: JsonSchema): string {
  return digestJson(schema);
}

/**
 * 엔진 도구 입력 봉투 — manifest 입력 스키마는 `properties.input`에 **그 객체 그대로**
 * 들어가고, 봉투 바깥의 `documentId`·`expectedRevision`·`includeDocument`만 추가한다.
 */
export function wrapEngineInputSchema(functionId: string, manifestInputSchema: JsonSchema): JsonSchema {
  return {
    type: 'object',
    title: `${functionId} input envelope`,
    description:
      `documentId로 세션에 바인딩된 문서를 지정하고, input에 ${functionId} manifest 입력 스키마를 그대로 넣는다.`
      + ' input 스키마는 도구 기술자와 엔진 검증·manifest가 같은 객체다.',
    additionalProperties: false,
    required: ['documentId', 'input'],
    properties: {
      documentId: DOCUMENT_ID_SCHEMA,
      input: manifestInputSchema,
      expectedRevision: EXPECTED_REVISION_SCHEMA,
      includeDocument: {
        type: 'boolean',
        default: false,
        description: '변경 후 문서 바이트(base64)를 결과 document에 실을지(기본 false, 불필요한 대용량 전송 금지).',
      },
    },
  };
}

/** 엔진 도구 공통 모듈 오류(정책·세션·리비전). 엔진 manifest 오류 코드에 더한다. */
const ENGINE_MODULE_ERRORS = [
  'PERMISSION_DENIED',
  'APPROVAL_REQUIRED',
  'DOCUMENT_NOT_FOUND',
  'SESSION_MISMATCH',
  'REVISION_REQUIRED',
  'TOOL_CANCELLED',
] as const;

function engineDescription(descriptor: AgentToolDescriptor, entry: ManifestFunctionEntry, effect: OfficeEffect, permission: OfficePermission): string {
  const base =
    `[${entry.displayName.ko}] ${descriptor.description} `
    + `functionId=${entry.functionId}; toolVersion=${entry.version}; effect=${effect}; defaultPermission=${permission}; `
    + 'documentId는 office_document_open|office_document_create가 발급한다.';
  return base.length <= 1024 ? base : `${base.slice(0, 1020)}...`;
}

/**
 * 도구 manifest 전수 생성 — 엔진 118 + 생명주기 6 = 124.
 * 이름 충돌·패턴 위반·스키마 크기 초과는 여기서 즉시 throw(fail-closed).
 */
export function buildOfficeToolManifests(
  manifests: readonly FormatFunctionManifest[] = DEFAULT_OFFICE_MANIFESTS,
): OfficeToolManifestEntry[] {
  const entries: OfficeToolManifestEntry[] = [];
  const names = new Set<string>();
  const descriptors = createAgentTools(manifests);
  const descriptorByFunctionId = new Map(descriptors.map((descriptor) => [descriptor.name, descriptor]));
  const seenFunctionIds = new Set<string>();

  const push = (entry: OfficeToolManifestEntry): void => {
    if (!MCPILOT_TOOL_NAME_PATTERN.test(entry.name)) {
      throw new Error(`Tool name "${entry.name}" violates MCPilot0001 TOOL_NAME_PATTERN ${MCPILOT_TOOL_NAME_PATTERN.source}`);
    }
    if (names.has(entry.name)) throw new Error(`Duplicate tool name "${entry.name}" in Office module registry`);
    names.add(entry.name);
    entries.push(entry);
  };

  for (const manifest of manifests) {
    for (const fn of manifest.functions) {
      const descriptor = descriptorByFunctionId.get(fn.functionId);
      if (!descriptor) throw new Error(`mcp-adapter descriptor missing for ${fn.functionId}`);
      if (seenFunctionIds.has(fn.functionId)) throw new Error(`Duplicate functionId ${fn.functionId}`);
      seenFunctionIds.add(fn.functionId);

      const effect = classifyEngineEffect(fn);
      const permission = defaultPermissionFor(effect);
      const requiresDocument = !fn.creates;
      const inputSchema = requiresDocument ? wrapEngineInputSchema(fn.functionId, descriptor.inputSchema) : descriptor.inputSchema;
      const outputSchema = descriptor.outputSchema;
      const errorCodes = [...new Set([...descriptor.errorCodes, ...ENGINE_MODULE_ERRORS])];

      push({
        name: toOfficeToolName(fn.functionId),
        functionId: fn.functionId,
        toolManifestVersion: OFFICE_MCP_TOOL_MANIFEST_VERSION,
        functionVersion: fn.version,
        kind: 'engine',
        format: manifest.format,
        title: fn.displayName,
        description: engineDescription(descriptor, fn, effect, permission),
        effect,
        defaultPermission: permission,
        destructive: effect === 'mutation' || effect === 'create' || effect === 'delete',
        readOnly: effect === 'read' || effect === 'validate',
        idempotent: fn.idempotent,
        creates: fn.creates,
        preservation: fn.preservation,
        errorCodes,
        inputSchema,
        outputSchema,
        inputSchemaDigest: schemaDigest(inputSchema),
        outputSchemaDigest: schemaDigest(outputSchema),
        sourceSchemaId: fn.input.schemaId,
        requiresDocument,
      });
    }
  }

  for (const source of LIFECYCLE_SOURCES) {
    const permission = defaultPermissionFor(source.effect);
    push({
      name: source.name,
      functionId: null,
      toolManifestVersion: OFFICE_MCP_TOOL_MANIFEST_VERSION,
      functionVersion: null,
      kind: 'lifecycle',
      format: 'all',
      title: source.title,
      description: source.description,
      effect: source.effect,
      defaultPermission: permission,
      destructive: source.destructive,
      readOnly: source.readOnly,
      idempotent: source.idempotent,
      creates: source.creates,
      preservation: null,
      errorCodes: source.errorCodes,
      inputSchema: source.inputSchema,
      outputSchema: source.outputSchema,
      inputSchemaDigest: schemaDigest(source.inputSchema),
      outputSchemaDigest: schemaDigest(source.outputSchema),
      sourceSchemaId: null,
      requiresDocument: source.name !== 'office_document_open'
        && source.name !== 'office_document_create'
        && source.name !== 'office_document_list',
    });
  }

  return entries.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
}

/** 도구 목록 + 요약 + 다이제스트(`tools/list` 응답 모양의 정본 요약). */
export function officeToolListJson(manifests: readonly FormatFunctionManifest[] = DEFAULT_OFFICE_MANIFESTS): {
  tools: OfficeToolManifestEntry[];
  count: number;
  engineCount: number;
  lifecycleCount: number;
  digest: string;
} {
  const tools = buildOfficeToolManifests(manifests);
  const engineCount = tools.filter((tool) => tool.kind === 'engine').length;
  return {
    tools,
    count: tools.length,
    engineCount,
    lifecycleCount: tools.length - engineCount,
    digest: digestJson(tools),
  };
}

/** 오류 정의 조회 — 레지스트리·문서·테스트가 같은 표를 쓴다. */
export function officeErrorCodes(): readonly string[] {
  return OFFICE_ERROR_DEFINITIONS.map((definition) => definition.code);
}

export type { FormatFunctionManifest };
