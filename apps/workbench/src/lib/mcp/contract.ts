/**
 * R2.0 Office MCP Module — Workbench(호스트 UI) 쪽 계약 (Pickle B, WO-PK0026-R20-0001-REV00).
 *
 * Pickle A의 확정 계약(`docs/engineering-a/wo-r20-a/CONTRACT.md`, `@pkpilot0026/office-mcp-module`
 * `office@2.0.0`, 도구 124개 · digest `3e1a1373…`)에 정렬했다. 중복 정의를 피하기 위해:
 *  - 효과·권한 타입은 A 모듈의 `types.ts`(`OfficeEffect` · `OfficePermission`)를 그대로 쓴다.
 *  - 도구 목록·이름·권한·digest는 A `registry.ts`의 `officeToolListJson()`이 단일 정본이다.
 *    B는 그 결과를 UI가 그릴 요약으로 옮기기만 한다(별도 분류 규칙·중복 도구 정의 없음).
 *
 * 원칙:
 *  - 브라우저 단독 빌드는 셸 명령·로컬 서버·임시 파일 접근을 시도하지 않는다. 호스트 브리지가
 *    주입되지 않으면 어떤 실행 경로도 시도하지 않고 "네이티브 호스트 전용" 안내만 한다.
 *  - 모듈 실행(workspace 등록·승인 훅·transport)은 네이티브 호스트(Desktop/Server)만 소유한다.
 *  - 모듈 상태 이름은 동결된 MCPilot0001 플랫폼 `ModuleState`와 같은 철자다.
 */

import type { DocumentFormat } from '@pkpilot0026/contracts';
import type { OfficeEffect, OfficePermission } from '@pkpilot0026/office-mcp-module/types';

/** MCP 도구 권한 — A 모듈의 `OfficePermission`(allow | ask | deny) 그대로. */
export type McpPermission = OfficePermission;

/** 도구 효과 분류 — A 모듈의 `OfficeEffect`(read/validate/mutation/create/delete/session) 그대로. */
export type McpEffect = OfficeEffect;

/** MCPilot0001 platform `ModuleState` + 우리 초기 상태(미등록). */
export type McpModuleState =
  | 'NOT_REGISTERED'
  | 'DISCOVERED'
  | 'VERIFIED'
  | 'INSTALLED'
  | 'ATTACHING'
  | 'ACTIVE'
  | 'DRAINING'
  | 'DETACHED'
  | 'FAILED'
  | 'REJECTED';

/** MCP client 연결 단계 — 재연결은 세대(generation)를 바꾼다. */
export type McpConnectionPhase =
  | 'disconnected'
  | 'connecting'
  | 'connected'
  | 'reconnecting'
  | 'cancelled'
  | 'error';

/** UI에 표시하는 도구 요약 한 건 — 원천은 A `registry.ts`의 `OfficeToolManifestEntry`. */
export interface McpToolSummary {
  /** MCP 도구 이름 — `functionId`의 `.` → `_` 단일 기계적 투영(`pptx_text_set`). 생명주기 도구는 `office_*`. */
  readonly name: string;
  /** 엔진 계약 함수 id 정본(예: `pptx.text.replace`). 생명주기 도구는 `null`. */
  readonly functionId: string | null;
  readonly kind: 'engine' | 'lifecycle';
  readonly format: DocumentFormat | 'all';
  readonly titleKo: string;
  readonly titleEn: string;
  readonly description: string;
  readonly effect: McpEffect;
  /** 기본 권한(레지스트리 `defaultPermission`) 또는 호스트 재정의 결과. */
  readonly permission: McpPermission;
  readonly permissionReason: string;
  readonly destructive: boolean;
  readonly readOnly: boolean;
  readonly idempotent: boolean | null;
  readonly creates: boolean;
  readonly preservation: string | null;
}

/** A 모듈 도구 정본 요약 — 패널이 보여 주는 전체 도구 표(124 = 엔진 118 + 생명주기 6). */
export interface McpManifestSummary {
  readonly moduleId: string;
  readonly moduleName: string;
  readonly moduleVersion: string;
  readonly toolManifestVersion: string;
  readonly contractVersion: string;
  readonly toolCount: number;
  readonly engineCount: number;
  readonly lifecycleCount: number;
  readonly formatCounts: Record<DocumentFormat | 'all', number>;
  readonly effectCounts: Record<McpEffect, number>;
  readonly permissionCounts: Record<McpPermission, number>;
  readonly tools: readonly McpToolSummary[];
  /** `officeToolListJson().digest` — A 정본 도구 목록 sha256. */
  readonly digest: string;
  readonly source: 'office-mcp-module/registry';
  /** R2.0 후보 산출물임을 표시한다(A 계약 정렬 완료, 최종 릴리스 아님). */
  readonly candidate: true;
}

/** 호스트가 알려 주는 모듈 상태. */
export interface McpModuleView {
  readonly moduleId: string;
  readonly name: string;
  readonly version: string;
  readonly state: McpModuleState;
  readonly toolCount: number;
  readonly registeredAt: string | null;
}

/** A 모듈 오류 봉투(`{ status:'error', code, message, recoverable, documentUnchanged, details? }`)의 표시 부분. */
export interface McpHostError {
  readonly code: string;
  readonly message: string;
  readonly recoverable?: boolean;
  readonly documentUnchanged?: boolean;
  /** A 모듈 `details` 그대로(예: EXTERNAL_MODIFICATION `{documentId,expectedDigest,actualDigest}`). */
  readonly details?: unknown;
}

/** 표준 MCP client 연결 상태. */
export interface McpConnectionView {
  readonly serverId: string;
  readonly state: McpConnectionPhase;
  readonly generation: number | null;
  readonly lastError: McpHostError | null;
}

/** MCP 세션에서 열린 문서 상태 — 호스트가 마지막 도구 결과로 추적한다(base revision 추적용). */
export interface McpDocumentState {
  readonly documentId: string;
  readonly revision: string;
  readonly dirty: boolean;
}

/** 세션에 등록되어 MCP client가 참조할 수 있는 파일 한 건 — A `OfficeDocumentInfo` 참조 필드와 같은 이름. */
export interface McpRegisteredFileView {
  readonly fileId: string;
  readonly fileName: string;
  readonly byteLength: number;
  readonly revision: string | null;
  readonly originalDigest: string | null;
  /** 호스트가 배정한 workspace id — `office_document_open`/`create` 인자에 쓴다. */
  readonly workspaceId?: string | null;
  /** workspace 루트 기준 상대 경로(파일 이름). */
  readonly path?: string | null;
  /** MCP 세션에 열려 있는 문서 상태(없으면 null). */
  readonly mcpDocument?: McpDocumentState | null;
}

/** 호스트가 돌려주는 스냅샷. */
export interface McpHostStatus {
  readonly host: { readonly name: string; readonly version: string };
  readonly module: McpModuleView;
  readonly connection: McpConnectionView;
  readonly files: readonly McpRegisteredFileView[];
  /** 네이티브 호스트의 MCP 서버 프로세스 상태(선택 — 구형 호스트는 없을 수 있다). */
  readonly server?: McpHostServerView;
}

/** 네이티브 호스트가 실행하는 MCP 서버 프로세스(실제 child process) 상태. */
export interface McpHostServerView {
  readonly state: 'stopped' | 'starting' | 'running' | 'error';
  readonly pid: number | null;
  readonly transport: 'stdio' | 'http';
  readonly lastError?: McpHostError | null;
}

/** host 승인 훅으로 올라온 실제 승인 요청 — A `OfficeApprovalRequest` + 요청 id/시각. */
export interface McpApprovalRequest {
  readonly requestId: string;
  readonly tool: string;
  readonly functionId: string | null;
  readonly effect: McpEffect;
  readonly permission: McpPermission;
  readonly documentId: string | null;
  readonly workspaceId: string | null;
  readonly path: string | null;
  readonly input: unknown;
  readonly requestedAt: string;
}

/** UI가 호스트로 돌려보내는 승인 결정. */
export type McpApprovalDecision = 'allow' | 'deny';

/** 호스트가 UI로 밀어 주는 이벤트. */
export type McpHostEvent =
  | { readonly type: 'approval-request'; readonly request: McpApprovalRequest }
  | { readonly type: 'approval-resolved'; readonly requestId: string; readonly decision: McpApprovalDecision }
  | { readonly type: 'status'; readonly status: McpHostStatus };

/** 호스트를 거친 MCP 도구 호출 1건의 결과 — 성공 structuredContent 또는 A 오류 봉투. */
export interface McpToolCallResult {
  readonly tool: string;
  readonly ok: boolean;
  readonly structuredContent: Record<string, unknown> | null;
  readonly error: McpHostError | null;
}

/**
 * 파일 등록 요청 — Workbench가 아는 현재 문서 정보만 넘긴다(경로·권한 판정은 호스트 몫).
 *
 * A 계약의 파일 식별은 host가 등록한 workspace root + 상대 `path`(`fileRef = office://<workspaceId>/<path>`)와
 * `documentId`·revision(`sha256:<12hex>:<byteLength>`)·`originalDigest`다. B는 문서 바이트를 보내지 않고
 * 이 참조 값만 넘긴다(명시적 export/handoff가 아닌 한 bytesBase64 미전송).
 */
export interface McpRegisterFileRequest {
  readonly documentId: string | null;
  readonly fileName: string;
  readonly byteLength: number;
  /** 엔진 세션 리비전(`sha256:<12hex>:<byteLength>` 형식) — 호스트가 대조한다. */
  readonly revision: string | null;
  /** 받은 그대로의 원본 digest(`sha256:<64hex>`) — A `OfficeDocumentInfo.originalDigest`와 같은 값. */
  readonly originalDigest: string | null;
}

/**
 * 네이티브 호스트 브리지 — 데스크톱 셸(또는 승인된 native host)이 주입하는 유일한 실행 경계.
 *
 * 브라우저 단독 빌드에는 이 객체가 없다. 이 브리지가 없으면 Workbench는 어떤 프로세스·서버·
 * 파일 접근도 시도하지 않는다. 실제 실행은 호스트가 `createOfficeMcpModule({ workspaces, approval, permissions? })`로
 * 모듈을 조립해 `MCPilot0001` Runtime(`stdio` 또는 loopback+Bearer HTTP)에 올리는 몫이다. 여기서는
 * 명령과 상태 스냅샷만 오간다.
 */
export interface OfficeMcpHostBridge {
  readonly kind: 'native';
  readonly name: string;
  readonly version: string;
  status(): Promise<McpHostStatus>;
  /** Office 모듈 등록(+기동) — 호스트가 실제 MCP 서버 프로세스를 띄우고 도구 124개를 올린다. */
  registerModule(): Promise<McpHostStatus>;
  /** Office 모듈 등록 해제 — 서버 프로세스를 정지하고 소유 도구만 제거된다. */
  unregisterModule(): Promise<McpHostStatus>;
  /** 등록된 모듈의 MCP 서버 프로세스를 기동한다. */
  start(): Promise<McpHostStatus>;
  /** 등록은 유지한 채 MCP 서버 프로세스만 정지한다. */
  stop(): Promise<McpHostStatus>;
  connect(): Promise<McpHostStatus>;
  /** MCP 세션 연결 해제 — 서버 프로세스도 정지한다(stdio 는 1프로세스=1세션). */
  disconnect(): Promise<McpHostStatus>;
  /** 세대를 바꿔 다시 연결한다(진행 중 호출은 자동 재전송하지 않는다). */
  reconnect(): Promise<McpHostStatus>;
  /** 진행 중 연결·호출 취소. 즉시 성공을 가장하지 않고 호스트가 돌려준 상태를 그대로 반영한다. */
  cancel(): Promise<McpHostStatus>;
  /** 허용 파일 등록 — 호스트가 사용자가 연 파일(대화상자·드롭 기록)로 확인한 경우에만 workspace 에 넣는다. */
  addDocument(request: McpRegisterFileRequest): Promise<McpHostStatus>;
  /** 허용 파일 해제 — MCP 서버에서 그 workspace 를 제거한다. */
  removeDocument(fileId: string): Promise<McpHostStatus>;
  /** 연결된 MCP 세션으로 도구를 실제 호출한다(ask 도구는 승인 이벤트로 UI에 묻는다). */
  callTool(name: string, args: unknown): Promise<McpToolCallResult>;
  /** UI의 승인/거절 결정을 호스트로 돌려보낸다. */
  respondApproval(requestId: string, decision: McpApprovalDecision): Promise<void>;
  /** 호스트 이벤트(승인 요청·결정·상태) 구독. */
  subscribe(listener: (event: McpHostEvent) => void): () => void;
}

/** 컨트롤러가 UI로 내는 피드백 한 줄. */
export interface McpFeedback {
  readonly kind: 'info' | 'ok' | 'warn' | 'error';
  /** 기계 판독용 코드(기본: `NATIVE_HOST_REQUIRED` · `MCP_OFF` · 호스트/모듈 오류 코드). */
  readonly code: string | null;
  readonly text: string;
}

/** 호스트 브리지가 거절한 파일 등록의 기본 오류 코드(사용자가 연 파일로 확인되지 않음). */
export const MCP_ERROR_DOCUMENT_NOT_ALLOWED = 'DOCUMENT_NOT_ALLOWED' as const;

/** UI가 코드와 함께 보여 주는 사람용 안내 — 오류 코드는 그대로 노출한다. */
export const MCP_ERROR_HINTS: Readonly<Record<string, string>> = {
  FILE_EXISTS: '같은 경로에 파일이 이미 있습니다(동시 생성 충돌 포함) — 덮어쓰지 않았습니다.',
  EXTERNAL_MODIFICATION: '연 뒤에 디스크 파일이 바뀌었습니다 — 덮어쓰지 않았습니다. 다시 열어 확인하세요(recoverable=false).',
  STALE_REVISION: '문서 리비전이 바뀌었습니다 — 최신 revision으로 다시 시도하세요.',
  SAVE_FAILED: '저장하지 못했습니다 — 원본은 그대로 보존됐습니다(잠금 대기 초과 lock-timeout 등).',
  APPROVAL_REQUIRED: 'ask 권한 도구가 호스트 승인을 받지 못했습니다 — 승인 UI에서 허용해야 실행됩니다.',
  PERMISSION_DENIED: '권한 정책이 이 도구(또는 배치 하위 명령)를 거부했습니다(delete 등은 기본 deny).',
  PATH_OUTSIDE_WORKSPACE: '허용 목록 밖의 경로입니다 — 허용 파일로 등록된 문서만 MCP가 열 수 있습니다.',
  DOCUMENT_NOT_ALLOWED: '사용자가 연 파일로 확인되지 않아 허용 목록에 넣지 않았습니다.',
  REVISION_REQUIRED: '변경 도구는 expectedRevision 이 필요합니다.',
  TOOL_CANCELLED: '진행 중 도구 호출이 취소되었습니다 — 문서는 변경되지 않았습니다.',
  SESSION_MISMATCH: '다른 MCP 세션에 바인딩된 문서입니다.',
  DOCUMENT_NOT_FOUND: '이 MCP 세션에 열린 문서가 아닙니다 — 먼저 열거나 재개방하세요.',
  FILE_NOT_FOUND: '허용 workspace 안에 그 파일이 없습니다.',
  WORKSPACE_NOT_FOUND: '허용 목록에 없는 workspace 입니다.',
  NATIVE_HOST_REQUIRED: 'MCP 모듈 실행은 네이티브 호스트(데스크톱 셸)에서만 가능합니다.',
  MODULE_NOT_REGISTERED: 'Office 모듈이 등록되어 있지 않습니다 — 먼저 모듈 등록을 하세요.',
  NOT_CONNECTED: 'MCP 세션이 연결되어 있지 않습니다 — 먼저 연결하세요.',
  // R2.0 P1-1 잔여 교정 — 설치 경계(선택 모듈 독립 설치) 상태 코드
  MCP_MODULE_NOT_INSTALLED: '선택 모듈(Office MCP Module)이 설치되어 있지 않습니다 — Office 설치본과 별개로 설치해야 합니다(압축 해제한 모듈의 node cli/office-mcp-module.mjs install).',
  MCP_MODULE_MANIFEST_INVALID: '설치된 선택 모듈의 manifest.json 이 손상되었거나 형식이 올바르지 않습니다 — 다시 설치하세요.',
  MCP_MODULE_CORRUPT: '설치된 선택 모듈 파일이 매니페스트와 일치하지 않습니다(누락 또는 해시 불일치) — 다시 설치하세요.',
  MCP_RUNTIME_MISSING: 'Node.js 런타임을 찾지 못했습니다 — 선택 모듈 실행에 필요한 런타임 의존성이 없습니다.',
  MCP_RUNTIME_INCOMPATIBLE: 'Node.js 런타임 버전이 선택 모듈의 요구 버전보다 낮거나 맞지 않습니다 — 요구 범위의 Node.js 를 설치하세요.',
  MCP_SDK_MISSING: 'frozen MCPilot0001 SDK 를 찾지 못했습니다 — SDK 경로(local.json 의 frozenSdkDir 또는 MCPILOT_DIR)와 필수 엔트리를 확인하세요.',
  MCP_SDK_INCOMPATIBLE: 'frozen MCPilot0001 SDK 버전이 선택 모듈의 호환 범위 밖입니다 — 호환되는 frozen SDK 를 사용하세요.',
};

/** 오류 코드 → UI 표시 문구(코드 원문 포함). */
export function describeMcpError(error: McpHostError): string {
  const hint = MCP_ERROR_HINTS[error.code];
  return hint === undefined
    ? `${error.code}: ${error.message}`
    : `${error.code} — ${hint} (${error.message})`;
}

/** A 모듈 오류 `details`의 핵심 필드를 사람이 읽는 한 줄로 옮긴다(없으면 null). */
export function describeMcpErrorDetails(error: McpHostError): string | null {
  const details = error.details;
  if (typeof details !== 'object' || details === null || Array.isArray(details)) return null;
  const record = details as Record<string, unknown>;
  const keys = [
    'documentId',
    'expectedRevision',
    'currentRevision',
    'expectedDigest',
    'actualDigest',
    'reason',
    'path',
    'workspaceId',
  ] as const;
  const parts: string[] = [];
  for (const key of keys) {
    const value = record[key];
    if (typeof value === 'string' && value !== '') parts.push(`${key}=${value}`);
  }
  return parts.length === 0 ? null : parts.join(' · ');
}

/** A 확정 모듈 식별자·버전 — `@pkpilot0026/office-mcp-module` registry 상수와 같다(테스트로 대조). */
export const MCP_OFFICE_MODULE_ID = 'office' as const;
export const MCP_OFFICE_MODULE_NAME = 'Office Standalone' as const;
export const MCP_OFFICE_MODULE_VERSION = '2.0.0' as const;
export const MCP_OFFICE_TOOL_MANIFEST_VERSION = '1.0.0' as const;
