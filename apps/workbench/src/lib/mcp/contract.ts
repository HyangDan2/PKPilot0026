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
}

/** 표준 MCP client 연결 상태. */
export interface McpConnectionView {
  readonly serverId: string;
  readonly state: McpConnectionPhase;
  readonly generation: number | null;
  readonly lastError: McpHostError | null;
}

/** 세션에 등록되어 MCP client가 참조할 수 있는 파일 한 건 — A `OfficeDocumentInfo` 참조 필드와 같은 이름. */
export interface McpRegisteredFileView {
  readonly fileId: string;
  readonly fileName: string;
  readonly byteLength: number;
  readonly revision: string | null;
  readonly originalDigest: string | null;
}

/** 호스트가 돌려주는 스냅샷. */
export interface McpHostStatus {
  readonly host: { readonly name: string; readonly version: string };
  readonly module: McpModuleView;
  readonly connection: McpConnectionView;
  readonly files: readonly McpRegisteredFileView[];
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
  /** Office 모듈 등록 — 호스트 Registry에 도구 124개를 올린다. */
  registerModule(): Promise<McpHostStatus>;
  /** Office 모듈 등록 해제 — 소유 도구만 제거된다. */
  unregisterModule(): Promise<McpHostStatus>;
  connect(): Promise<McpHostStatus>;
  /** 세대를 바꿔 다시 연결한다(진행 중 호출은 자동 재전송하지 않는다). */
  reconnect(): Promise<McpHostStatus>;
  /** 진행 중 연결·호출 취소. 즉시 성공을 가장하지 않고 호스트가 돌려준 상태를 그대로 반영한다. */
  cancel(): Promise<McpHostStatus>;
  /** 현재 문서를 세션 파일로 등록 — 호스트 승인 정책을 따른다. */
  registerFile(request: McpRegisterFileRequest): Promise<McpHostStatus>;
}

/** 컨트롤러가 UI로 내는 피드백 한 줄. */
export interface McpFeedback {
  readonly kind: 'info' | 'ok' | 'warn' | 'error';
  /** 기계 판독용 코드(기본: `NATIVE_HOST_REQUIRED` · `MCP_OFF` · 호스트/모듈 오류 코드). */
  readonly code: string | null;
  readonly text: string;
}

/** A 확정 모듈 식별자·버전 — `@pkpilot0026/office-mcp-module` registry 상수와 같다(테스트로 대조). */
export const MCP_OFFICE_MODULE_ID = 'office' as const;
export const MCP_OFFICE_MODULE_NAME = 'Office Standalone' as const;
export const MCP_OFFICE_MODULE_VERSION = '2.0.0' as const;
export const MCP_OFFICE_TOOL_MANIFEST_VERSION = '1.0.0' as const;
