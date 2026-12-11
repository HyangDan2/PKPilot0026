/**
 * `@pkpilot0026/mcp-adapter` — Agent/MCP 호출 어댑터 (WO-0005A A502).
 *
 * **MCP 서버 구현이 아니다.** 서버 프레임워크는 R2.0(MCPilot0001 Module SDK) 범위다.
 * 여기서 고정하는 것은 그 서버가 쓸 **계약과 실행 경로**뿐이다:
 *
 *  1. 함수 manifest → 도구 기술자(`tools/list` 응답 모양)
 *  2. 도구 호출 → `DocumentSession.execute()` (Headless 경로 그대로)
 *  3. 결과 → JSON 전송 형태(바이트는 base64) — 런타임·전송과 무관한 한 모양
 *
 * 그래서 R2.0에서 프레임워크를 얹어도 실행 경로가 새로 생기지 않는다. 도구 정의를
 * 손으로 쓰지 않고 manifest에서 생성하므로, 함수를 추가하면 도구도 자동으로 생긴다.
 */

import {
  COMMON_ERROR_CODES,
  type DocumentSession,
  type ErrorCode,
  type FormatFunctionManifest,
  type HeadlessInvocationResult,
  type ManifestFunctionEntry,
  type OperationError,
} from '@pkpilot0026/contracts';
import { digestBytes, invokeFunction, sha256Hex, utf8Bytes } from '@pkpilot0026/core';

export const MCP_ADAPTER_VERSION = '1.0.0' as const;

/** `tools/list`가 돌려줄 도구 하나. MCP의 `Tool`과 같은 필드 이름을 쓴다. */
export interface AgentToolDescriptor {
  name: string;
  /** 모델이 읽는 설명 — 한국어·영어를 함께 둔다. */
  description: string;
  title: { ko: string; en: string };
  inputSchema: ManifestFunctionEntry['input']['schema'];
  outputSchema: ManifestFunctionEntry['output']['schema'];
  /** 이 도구가 낼 수 있는 오류 코드(모델이 복구 판단에 쓴다). */
  errorCodes: ErrorCode[];
  annotations: {
    /** 문서를 바꾸는가. */
    destructive: boolean;
    /** 같은 입력이면 같은 결과인가(모르면 null). */
    idempotent: boolean | null;
    /** 새 문서를 만드는가. */
    creates: boolean;
    preservation: ManifestFunctionEntry['preservation'];
  };
}

/** 도구 호출 결과 — 전송 형태(JSON). 바이트는 base64. */
export interface AgentToolResult {
  ok: boolean;
  tool: string;
  value: unknown;
  error: (OperationError & { recoverable: boolean }) | null;
  changedParts: string[];
  revisionBefore: string;
  revisionAfter: string;
  /** 문서가 바뀌었고 호출자가 바이트를 요청했을 때만. */
  document: { bytesBase64: string; byteLength: number; sha256: string } | null;
}

function base64(bytes: Uint8Array): string {
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  let out = '';
  for (let i = 0; i < bytes.length; i += 3) {
    const a = bytes[i] ?? 0;
    const b = bytes[i + 1];
    const c = bytes[i + 2];
    const triplet = (a << 16) | ((b ?? 0) << 8) | (c ?? 0);
    out += alphabet[(triplet >> 18) & 63]!;
    out += alphabet[(triplet >> 12) & 63]!;
    out += b === undefined ? '=' : alphabet[(triplet >> 6) & 63]!;
    out += c === undefined ? '=' : alphabet[triplet & 63]!;
  }
  return out;
}

/**
 * manifest → 도구 기술자. 정렬은 함수 id 순 — 도구 목록이 빌드마다 흔들리지 않는다.
 * 쓰기 함수는 `destructive: true`, 조회 함수는 `false`로 표시한다(모델의 승인 판단용).
 */
export function createAgentTools(manifests: readonly FormatFunctionManifest[]): AgentToolDescriptor[] {
  const tools: AgentToolDescriptor[] = [];
  for (const manifest of manifests) {
    for (const entry of manifest.functions) {
      tools.push({
        name: entry.functionId,
        description:
          `[${entry.displayName.ko}] ${manifest.format.toUpperCase()} 문서 함수. ` +
          `보존 등급 ${entry.preservation}, 오류 코드 ${entry.errorCodes.join('/')}.`,
        title: entry.displayName,
        inputSchema: entry.input.schema,
        outputSchema: entry.output.schema,
        errorCodes: entry.errorCodes,
        annotations: {
          destructive: isWritingFunction(entry.functionId),
          idempotent: entry.idempotent,
          creates: entry.creates,
          preservation: entry.preservation,
        },
      });
    }
  }
  return tools.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
}

/**
 * 쓰기 여부 — 함수 이름이 아니라 **동작 분류**로 정한다. 조회 동사 목록에 없으면 쓰기로
 * 본다(모르는 함수를 안전한 쪽으로 분류한다).
 */
const READ_VERBS = ['inspect', 'list', 'find', 'capability', 'status', 'state', 'check'];

export function isWritingFunction(functionId: string): boolean {
  const verb = functionId.split('.').pop() ?? '';
  return !READ_VERBS.includes(verb);
}

/** manifest들에서 도구 기술자 JSON(`tools/list` 응답 본문)을 만든다. */
export function toolListJson(manifests: readonly FormatFunctionManifest[]): {
  tools: AgentToolDescriptor[];
  count: number;
  digest: string;
} {
  const tools = createAgentTools(manifests);
  return { tools, count: tools.length, digest: digestBytes(utf8Bytes(JSON.stringify(tools))) };
}

export interface InvokeToolOptions {
  /** 변경이 있으면 문서 바이트를 결과에 실을지. */
  includeDocument?: boolean;
  expectedRevision?: string;
}

/**
 * 도구 호출 — 세션에 그대로 위임한다. 도구 이름이 곧 함수 id이므로 매핑 표가 없다.
 * 정의되지 않은 도구는 `UNSUPPORTED_FEATURE`로 끝난다(엔진과 같은 규칙).
 */
export async function invokeAgentTool(
  session: DocumentSession,
  tool: string,
  args: unknown = {},
  options: InvokeToolOptions = {},
): Promise<AgentToolResult> {
  const result: HeadlessInvocationResult = await invokeFunction(session, {
    functionId: tool,
    request: args,
    ...(options.expectedRevision ? { expectedRevision: options.expectedRevision } : {}),
  });
  const wantsDocument = options.includeDocument ?? false;
  const changed = result.changedParts.length > 0;
  const bytes = wantsDocument && changed ? await session.export() : null;
  return {
    ok: result.ok,
    tool,
    value: result.ok ? (result.value ?? null) : null,
    error: result.ok ? null : (result.error ?? null),
    changedParts: result.changedParts,
    revisionBefore: result.revisionBefore,
    revisionAfter: result.revisionAfter,
    document: bytes
      ? { bytesBase64: base64(bytes), byteLength: bytes.length, sha256: sha256Hex(bytes) }
      : null,
  };
}

/** 오류 계약 요약 — Agent가 재시도 판단에 쓰는 표. */
export function errorContractTable(): Array<{ code: ErrorCode; recoverable: boolean; documentUnchanged: boolean; summary: string }> {
  return COMMON_ERROR_CODES.map(({ code, recoverable, documentUnchanged, summary }) => ({
    code,
    recoverable,
    documentUnchanged,
    summary,
  }));
}
