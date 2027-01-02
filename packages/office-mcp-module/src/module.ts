/**
 * R2.0 Office MCP Module — MCPilot0001 호환 Office 모듈 조립.
 *
 * 실행 경로는 하나다:
 *   tools/call → (MCPilot0001 Harness Ajv 입력 검증) → 이 핸들러
 *     → 정책(allow/ask/deny) · host 승인 · 세션/리비전/digest 확인
 *     → `invokeAgentTool(session, functionId, input, {expectedRevision, includeDocument})`
 *     → Common Engine `DocumentSession`
 *     → `structuredContent` (manifest outputSchema와 일치하는 ExecutionResult 봉투 + 모듈 필드)
 *   실패는 모두 `isError: true` + `content[0].text` JSON `{ code, message, details?, ... }`.
 *   성공 응답은 결코 실패를 숨기지 않고, 실패 응답은 성공으로 바뀌지 않는다.
 */

import type { JsonSchema } from '@pkpilot0026/contracts';
import { sha256Hex } from '@pkpilot0026/core';
import { invokeAgentTool } from '@pkpilot0026/mcp-adapter';
import { createDocx } from '@pkpilot0026/docx/create';
import { createPptx } from '@pkpilot0026/pptx/create';

import { OfficeDocumentManager, type OpenDocumentRecord } from './documents.js';
import {
  normalizeThrownError,
  officeErrorResult,
  OfficeModuleError,
} from './errors.js';
import {
  classifyEngineEffect,
  defaultPermissionFor,
  effectLookupFromManifests,
  inspectBatchSubcommands,
  isOfficePermission,
} from './policy.js';
import {
  buildOfficeToolManifests,
  DEFAULT_OFFICE_MANIFESTS,
  OFFICE_MCP_MODULE_ID,
  OFFICE_MCP_MODULE_NAME,
  OFFICE_MCP_MODULE_VERSION,
  type OfficeToolManifestEntry,
} from './registry.js';
import type {
  OfficeApprovalRequest,
  OfficeContentBlock,
  OfficeExecutionContext,
  OfficeMcpModule,
  OfficeModuleOptions,
  OfficePermission,
  OfficeToolAnnotations,
  OfficeToolDefinition,
  OfficeToolResult,
} from './types.js';

const MODULE_VERSION_PATTERN = /^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/;
const MODULE_ID_PATTERN = /^[a-z0-9][a-z0-9_-]{1,31}$/;

function logSafe(
  ctx: OfficeExecutionContext,
  level: 'debug' | 'info' | 'warn' | 'error',
  message: string,
  fields?: Record<string, unknown>,
): void {
  const logger = ctx?.logger;
  if (logger && typeof logger[level] === 'function') {
    try {
      logger[level](message, fields);
    } catch {
      // 로깅 실패가 도구 실행 결과를 바꾸지 않는다.
    }
  }
}

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function annotationsFor(entry: OfficeToolManifestEntry): OfficeToolAnnotations {
  if (entry.kind === 'lifecycle') {
    return {
      title: `${entry.title.ko} (${entry.title.en})`,
      readOnlyHint: entry.readOnly,
      destructiveHint: entry.destructive,
      ...(entry.idempotent !== null ? { idempotentHint: entry.idempotent } : {}),
      openWorldHint: false,
    };
  }
  return {
    title: `${entry.title.ko} (${entry.title.en})`,
    readOnlyHint: entry.readOnly,
    destructiveHint: entry.destructive,
    ...(entry.idempotent !== null ? { idempotentHint: entry.idempotent } : {}),
    openWorldHint: false,
  };
}

function successResult(structured: Record<string, unknown>, contentSummary?: Record<string, unknown>): OfficeToolResult {
  const content: OfficeContentBlock[] = [{ type: 'text', text: JSON.stringify(contentSummary ?? structured) }];
  return { content, structuredContent: structured };
}

/** 엔진 create 함수(새 문서 바이트) 2종 — 세션 없이 기존 생성 엔트리만 호출한다. */
async function runCreateEngineFunction(
  entry: OfficeToolManifestEntry,
  input: Record<string, unknown>,
): Promise<OfficeToolResult> {
  let bytes: Uint8Array;
  if (entry.functionId === 'pptx.presentation.create') {
    bytes = await createPptx(input as Parameters<typeof createPptx>[0]);
  } else if (entry.functionId === 'docx.document.create') {
    bytes = await createDocx(input as Parameters<typeof createDocx>[0]);
  } else {
    throw new OfficeModuleError('UNSUPPORTED_FEATURE', `Create function is not wired: ${String(entry.functionId)}`);
  }
  const sha256 = sha256Hex(bytes);
  const structured: Record<string, unknown> = {
    format: entry.format,
    bytes: Buffer.from(bytes).toString('base64'),
    byteLength: bytes.length,
    sha256,
  };
  const contentSummary = {
    format: entry.format,
    byteLength: bytes.length,
    sha256,
    bytesOmitted: 'bytes(base64)는 structuredContent.bytes에 있다.',
  };
  return successResult(structured, contentSummary);
}

async function runEngineDocumentFunction(
  entry: OfficeToolManifestEntry,
  input: Record<string, unknown>,
  record: OpenDocumentRecord,
): Promise<OfficeToolResult> {
  const request = input.input;
  if (!isPlainObject(request)) {
    throw new OfficeModuleError('INVALID_REQUEST', 'input must be a JSON object matching the manifest input schema', {
      field: 'input',
    });
  }
  const includeDocument = input.includeDocument === true;
  const expectedRevision = typeof input.expectedRevision === 'string' ? input.expectedRevision : undefined;
  const result = await invokeAgentTool(record.session, entry.functionId!, request, {
    includeDocument,
    ...(expectedRevision ? { expectedRevision } : {}),
  });
  if (!result.ok) {
    const error = result.error;
    return officeErrorResult(
      error?.code ?? 'INTERNAL',
      error?.message ?? 'Office engine returned an error',
      {
        ...(error?.details ? { engineDetails: error.details } : {}),
        ...(error?.partName ? { partName: error.partName } : {}),
        ...(error?.object ? { object: error.object } : {}),
        tool: entry.name,
        functionId: entry.functionId,
        documentId: record.documentId,
        revision: record.session.revision.revision,
      },
    );
  }
  const meta = {
    functionId: entry.functionId!,
    functionVersion: entry.functionVersion ?? '1.0.0',
    documentType: record.format,
    revisionBefore: result.revisionBefore,
    revisionAfter: result.revisionAfter,
    changedParts: result.changedParts,
  };
  const structured: Record<string, unknown> = {
    ok: true,
    ...(result.value !== undefined ? { value: result.value } : {}),
    meta,
    tool: entry.name,
    documentId: record.documentId,
  };
  let contentSummary: Record<string, unknown> | undefined;
  if (result.document) {
    structured.document = {
      documentId: record.documentId,
      revision: result.revisionAfter,
      sha256: result.document.sha256,
      byteLength: result.document.byteLength,
      bytesBase64: result.document.bytesBase64,
    };
    contentSummary = {
      ...structured,
      document: {
        documentId: record.documentId,
        revision: result.revisionAfter,
        sha256: result.document.sha256,
        byteLength: result.document.byteLength,
        bytesOmitted: 'bytesBase64는 structuredContent.document에 있다(includeDocument=true).',
      },
    };
  }
  return successResult(structured, contentSummary);
}

interface ModuleInternals {
  readonly manager: OfficeDocumentManager;
  readonly byName: ReadonlyMap<string, OfficeToolManifestEntry>;
  readonly byFunctionId: ReadonlyMap<string, OfficeToolManifestEntry>;
  readonly resolvePermission: (entry: OfficeToolManifestEntry) => OfficePermission;
  readonly resolvePermissionForFunctionId: (functionId: string) => OfficePermission;
  readonly approval: OfficeModuleOptions['approval'];
  readonly effectLookup: ReturnType<typeof effectLookupFromManifests>;
}

async function requestApproval(
  internals: ModuleInternals,
  entry: OfficeToolManifestEntry,
  permission: OfficePermission,
  rawInput: Record<string, unknown>,
  record: OpenDocumentRecord | null,
): Promise<void> {
  if (permission !== 'ask') return;
  const request: OfficeApprovalRequest = {
    tool: entry.name,
    functionId: entry.functionId,
    effect: entry.effect,
    permission,
    documentId:
      record?.documentId ?? (typeof rawInput.documentId === 'string' ? rawInput.documentId : null),
    ...(record
      ? { workspaceId: record.workspaceId, path: record.relativePath }
      : {
          ...(typeof rawInput.workspaceId === 'string' ? { workspaceId: rawInput.workspaceId } : {}),
          ...(typeof rawInput.path === 'string' ? { path: rawInput.path } : {}),
        }),
    input: entry.kind === 'engine' && entry.requiresDocument ? (rawInput.input ?? null) : rawInput,
  };
  if (!internals.approval) {
    throw new OfficeModuleError(
      'APPROVAL_REQUIRED',
      `Tool "${entry.name}" requires host approval, but no host approval handler is configured`,
      { tool: entry.name, effect: entry.effect, reason: 'no-host-approval-handler' },
    );
  }
  let approved = false;
  try {
    approved = (await internals.approval(request)) === true;
  } catch {
    approved = false;
  }
  if (!approved) {
    throw new OfficeModuleError(
      'APPROVAL_REQUIRED',
      `Host approval was not granted for "${entry.name}"`,
      { tool: entry.name, effect: entry.effect, reason: 'denied-by-host' },
    );
  }
}

async function dispatchLifecycle(
  entry: OfficeToolManifestEntry,
  internals: ModuleInternals,
  rawInput: Record<string, unknown>,
  ctx: OfficeExecutionContext,
  record: OpenDocumentRecord | null,
): Promise<OfficeToolResult> {
  const sessionKey = ctx.session as unknown as object;
  switch (entry.name) {
    case 'office_document_open': {
      const result = await internals.manager.open(sessionKey, {
        workspaceId: rawInput.workspaceId as string,
        path: rawInput.path as string,
        ...(typeof rawInput.documentId === 'string' ? { documentId: rawInput.documentId } : {}),
      });
      return successResult({ ok: true, document: result.info, validation: result.validation });
    }
    case 'office_document_create': {
      const result = await internals.manager.create(sessionKey, {
        workspaceId: rawInput.workspaceId as string,
        path: rawInput.path as string,
        format: rawInput.format as 'pptx' | 'docx' | 'xlsx',
        ...(typeof rawInput.documentId === 'string' ? { documentId: rawInput.documentId } : {}),
        ...(rawInput.spec !== undefined ? { spec: rawInput.spec } : {}),
      });
      return successResult({ ok: true, document: result.info, validation: result.validation });
    }
    case 'office_document_validate': {
      const result = internals.manager.validate(sessionKey, (record ?? internals.manager.requireDocument(sessionKey, rawInput.documentId)).documentId);
      return successResult({ ok: true, ...result });
    }
    case 'office_document_save': {
      const saved = await internals.manager.save(sessionKey, {
        documentId: (record ?? internals.manager.requireDocument(sessionKey, rawInput.documentId)).documentId,
        expectedRevision: rawInput.expectedRevision as string,
      });
      return successResult({ ok: true, saved });
    }
    case 'office_document_close': {
      const closed = internals.manager.close(sessionKey, rawInput.documentId as string);
      return successResult({ ok: true, ...closed });
    }
    case 'office_document_list': {
      const listing = internals.manager.list(sessionKey);
      return successResult({ ok: true, ...listing });
    }
    default:
      throw new OfficeModuleError('UNSUPPORTED_FEATURE', `Unknown lifecycle tool: ${entry.name}`);
  }
}

async function handleToolCall(
  entry: OfficeToolManifestEntry,
  rawInput: unknown,
  ctx: OfficeExecutionContext,
  internals: ModuleInternals,
): Promise<OfficeToolResult> {
  try {
    if (!isPlainObject(rawInput)) {
      return officeErrorResult('INVALID_ARGUMENTS', 'Tool arguments must be a JSON object');
    }
    if (ctx.signal?.aborted) {
      return officeErrorResult('TOOL_CANCELLED', 'Tool call was cancelled before execution', { tool: entry.name });
    }

    const permission = internals.resolvePermission(entry);
    if (permission === 'deny') {
      return officeErrorResult(
        'PERMISSION_DENIED',
        `Policy denies tool "${entry.name}" (effect=${entry.effect}, permission=deny)`,
        { tool: entry.name, functionId: entry.functionId, effect: entry.effect, permission },
      );
    }

    let record: OpenDocumentRecord | null = null;
    if (entry.requiresDocument) {
      record = internals.manager.requireDocument(ctx.session as unknown as object, rawInput.documentId);
      const currentRevision = record.session.revision.revision;
      const expected = rawInput.expectedRevision;
      const mutating = entry.effect === 'mutation' || entry.effect === 'delete' || entry.effect === 'create';
      if (mutating) {
        if (typeof expected !== 'string' || expected.length === 0) {
          throw new OfficeModuleError(
            'REVISION_REQUIRED',
            `Tool "${entry.name}" changes state and requires expectedRevision`,
            { tool: entry.name, documentId: record.documentId, currentRevision },
          );
        }
        if (expected !== currentRevision) {
          throw new OfficeModuleError('STALE_REVISION', 'expectedRevision does not match current document revision', {
            tool: entry.name,
            documentId: record.documentId,
            expectedRevision: expected,
            currentRevision,
          });
        }
      } else if (expected !== undefined && expected !== currentRevision) {
        throw new OfficeModuleError('STALE_REVISION', 'expectedRevision does not match current document revision', {
          tool: entry.name,
          documentId: record.documentId,
          expectedRevision: expected,
          currentRevision,
        });
      }

      // 배치·트랜잭션 하위 명령이 delete/미등록 정책을 우회하지 못하게 같은 정책으로 검사한다.
      if (entry.kind === 'engine' && entry.functionId) {
        const violations = inspectBatchSubcommands(
          entry.functionId,
          rawInput.input,
          internals.effectLookup,
          internals.resolvePermissionForFunctionId,
        );
        if (violations.length > 0) {
          return officeErrorResult(
            'PERMISSION_DENIED',
            `Batch contains sub-commands denied by policy: ${violations.map((violation) => violation.functionId).join(', ')}`,
            { tool: entry.name, functionId: entry.functionId, violations },
          );
        }
      }
    }

    await requestApproval(internals, entry, permission, rawInput, record);
    if (ctx.signal?.aborted) {
      return officeErrorResult('TOOL_CANCELLED', 'Tool call was cancelled before execution', { tool: entry.name });
    }

    if (entry.kind === 'lifecycle') {
      return await dispatchLifecycle(entry, internals, rawInput, ctx, record);
    }
    if (!entry.requiresDocument) {
      return await runCreateEngineFunction(entry, rawInput);
    }
    return await runEngineDocumentFunction(entry, rawInput, record!);
  } catch (error) {
    const normalized = normalizeThrownError(error);
    logSafe(ctx, normalized.code === 'INTERNAL' ? 'error' : 'warn', 'office tool error', {
      tool: entry.name,
      functionId: entry.functionId,
      code: normalized.code,
    });
    return officeErrorResult(normalized.code, normalized.message, normalized.details);
  }
}

function toolDefinitionFor(
  entry: OfficeToolManifestEntry,
  internals: ModuleInternals,
): OfficeToolDefinition {
  return {
    name: entry.name,
    title: `${entry.title.ko} (${entry.title.en})`,
    description: entry.description,
    inputSchema: entry.inputSchema as JsonSchema,
    outputSchema: entry.outputSchema as JsonSchema,
    annotations: annotationsFor(entry),
    handler: (input, ctx) => handleToolCall(entry, input, ctx, internals),
  };
}

/**
 * MCPilot0001 Runtime에 그대로 등록할 수 있는 Office Module을 만든다.
 * 반환 객체는 frozen `@mcpilot/sdk`의 `McpModule`(`defineModule` 아이덴티티)과 구조 호환이다.
 */
export function createOfficeMcpModule(options: OfficeModuleOptions): OfficeMcpModule {
  const moduleId = options.moduleId ?? OFFICE_MCP_MODULE_ID;
  const moduleName = options.moduleName ?? OFFICE_MCP_MODULE_NAME;
  const moduleVersion = options.moduleVersion ?? OFFICE_MCP_MODULE_VERSION;
  if (!MODULE_ID_PATTERN.test(moduleId)) {
    throw new Error(`Invalid Office module id: ${moduleId} (pattern ${MODULE_ID_PATTERN.source})`);
  }
  if (!MODULE_VERSION_PATTERN.test(moduleVersion)) {
    throw new Error(`Invalid Office module version (semver required): ${moduleVersion}`);
  }

  const entries = buildOfficeToolManifests(DEFAULT_OFFICE_MANIFESTS);
  const byName = new Map(entries.map((entry) => [entry.name, entry] as const));
  const byFunctionId = new Map(
    entries.filter((entry) => entry.functionId !== null).map((entry) => [entry.functionId!, entry] as const),
  );

  const overrides: Record<string, OfficePermission> = {};
  for (const [toolName, permission] of Object.entries(options.permissions ?? {})) {
    if (!byName.has(toolName)) {
      throw new Error(`Permission override for unknown tool: ${toolName}`);
    }
    if (typeof permission !== 'string' || !isOfficePermission(permission)) {
      throw new Error(`Invalid permission for ${toolName}: ${String(permission)}`);
    }
    overrides[toolName] = permission;
  }

  const resolvePermission = (entry: OfficeToolManifestEntry): OfficePermission =>
    overrides[entry.name] ?? entry.defaultPermission;
  const resolvePermissionForFunctionId = (functionId: string): OfficePermission => {
    const entry = byFunctionId.get(functionId);
    if (!entry) return 'deny';
    return resolvePermission(entry);
  };

  const internals: ModuleInternals = {
    manager: new OfficeDocumentManager(options.workspaces, {
      ...(options.maxDocumentBytes !== undefined ? { maxDocumentBytes: options.maxDocumentBytes } : {}),
    }),
    byName,
    byFunctionId,
    resolvePermission,
    resolvePermissionForFunctionId,
    approval: options.approval,
    effectLookup: effectLookupFromManifests(DEFAULT_OFFICE_MANIFESTS),
  };

  const tools: OfficeToolDefinition[] = entries.map((entry) => toolDefinitionFor(entry, internals));

  return {
    id: moduleId,
    name: moduleName,
    version: moduleVersion,
    tools,
    init(ctx): void {
      if (ctx?.logger && typeof ctx.logger.info === 'function') {
        ctx.logger.info('office mcp module initialized', {
          moduleId,
          version: moduleVersion,
          tools: tools.length,
          workspaces: options.workspaces.map((workspace) => workspace.id),
        });
      }
    },
  };
}

/** 테스트·문서 도구가 쓰는 효과 분류 재노출. */
export { classifyEngineEffect, defaultPermissionFor };
