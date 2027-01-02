/**
 * `@pkpilot0026/office-mcp-module` — R2.0 Office MCP Module (WO-PK0026-R20-0001, Pickle A).
 *
 * frozen `MCPilot0001` Module SDK(`@mcpilot/sdk@0.1.0-alpha`)와 구조 호환되는 Office 모듈.
 * `createOfficeMcpModule()`이 돌려주는 객체를 `MCPilot0001` Runtime의 `modules`에 그대로
 * 넣으면 표준 MCP `tools/list`·`tools/call`로 Office Common Engine 118함수 + 생명주기 6도구가
 * 노출된다. 자체 MCP 서버 프레임워크·별도 Office 엔진은 없다.
 *
 * ```ts
 * import { createOfficeMcpModule } from '@pkpilot0026/office-mcp-module';
 *
 * const office = createOfficeMcpModule({
 *   workspaces: [{ id: 'work', root: '/abs/path/to/workspace' }],
 *   approval: async (request) => hostPolicy.approve(request), // mutation/생성/저장 = ask
 * });
 * // MCPilot0001: McpilotRuntime.create({ config, modules: [office] })
 * ```
 */

export { createOfficeMcpModule } from './module.js';
export {
  ArtifactStore,
  DEFAULT_ARTIFACT_TTL_MS,
  MAX_ARTIFACT_UPLOAD_BYTES,
  inferArtifactKind,
  type ApplyArtifactChangesInput,
  type ArtifactKind,
  type ArtifactMetadata,
  type ArtifactOperation,
  type ArtifactRecord,
  type ArtifactRole,
  type ArtifactStoreOptions,
  type CopyArtifactMediaInput,
  type CreateArtifactInput,
  type ReadArtifactOptions,
} from './artifact-store.js';
export {
  createOfficeMcpHttpServer,
  type OfficeMcpHttpServer,
  type OfficeMcpHttpServerOptions,
} from './http-server.js';
export {
  LibreOfficeRenderer,
  LibreOfficeUnavailableError,
  RenderPageRangeError,
  DEFAULT_RENDER_DPI,
  MIN_RENDER_DPI,
  MAX_RENDER_DPI,
  DEFAULT_MAX_CONCURRENT_RENDERS,
  MIN_CONCURRENT_RENDERS,
  MAX_CONCURRENT_RENDERS,
  DEFAULT_COMMAND_TIMEOUT_MS,
  DEFAULT_CACHE_MAX_ENTRIES,
  type CommandResult,
  type CommandRunner,
  type LibreOfficeRendererOptions,
  type RenderedDocumentMeta,
  type RenderedDocument,
  type RenderedPage,
} from './libreoffice-renderer.js';
export {
  buildOfficeToolManifests,
  officeToolListJson,
  officeErrorCodes,
  toOfficeToolName,
  wrapEngineInputSchema,
  DEFAULT_OFFICE_MANIFESTS,
  MCPILOT_TOOL_NAME_PATTERN,
  OFFICE_MCP_MODULE_ID,
  OFFICE_MCP_MODULE_NAME,
  OFFICE_MCP_MODULE_VERSION,
  OFFICE_MCP_TOOL_MANIFEST_VERSION,
  XLSX_CREATE_SPEC_SCHEMA,
  type OfficeToolManifestEntry,
} from './registry.js';
export {
  OFFICE_ERROR_DEFINITIONS,
  OfficeModuleError,
  officeErrorDefinition,
  officeErrorPayload,
  officeErrorResult,
  normalizeThrownError,
  type OfficeErrorCode,
  type OfficeErrorDefinition,
  type OfficeErrorPayload,
  type OfficeModuleErrorCode,
  type OfficePlatformErrorCode,
} from './errors.js';
export {
  OFFICE_READ_VERBS,
  OFFICE_DELETE_VERBS,
  OFFICE_DENIED_RESERVED_EFFECTS,
  classifyEngineEffect,
  defaultPermissionFor,
  effectLookupFromManifests,
  functionVerb,
  inspectBatchSubcommands,
  isOfficeEffect,
  isOfficePermission,
  type EffectLookup,
  type SubcommandViolation,
} from './policy.js';
export {
  OfficeWorkspaceRegistry,
  fileRefFor,
  type ResolvedWorkspaceTarget,
} from './workspace.js';
export {
  OfficeDocumentManager,
  DEFAULT_MAX_DOCUMENT_BYTES,
  workbookFromCreateSpec,
  type OpenDocumentRecord,
  type OpenDocumentResult,
  type CreateDocumentInput,
  type SaveDocumentResult,
  type ValidateDocumentResult,
} from './documents.js';
export type {
  OfficeApprovalHandler,
  OfficeApprovalRequest,
  OfficeContentBlock,
  OfficeDocumentInfo,
  OfficeDocumentListEntry,
  OfficeDocumentValidation,
  OfficeEffect,
  OfficeExecutionContext,
  OfficeLogger,
  OfficeMcpModule,
  OfficeModuleContext,
  OfficeModuleOptions,
  OfficePermission,
  OfficeRuntimeLimitsView,
  OfficeToolAnnotations,
  OfficeToolDefinition,
  OfficeToolResult,
  OfficeWorkspaceDefinition,
} from './types.js';
