# R2.0 Office MCP Module — frozen MCPilot0001 호환성 분석 (Pickle A)

- 이슈: `HyangDan2/PKPilot0026#86` · 기준 `beta@0dcfe41b7988d103f5c2c659e2641f512c54e936` (Contract v1.3.0)
- 참조: `HyangDan2/MCPilot0001` **v0.1.0-alpha FROZEN** (`beta` 동결, `main` 병합 없음) — **read-only 참조만, core 수정·의존성 변경 없음**

## 1. 확인한 frozen 표면 (MCPilot0001 `FREEZE.md`·패키지 `dist` 실물 기준)

| 항목 | 동결 값 | Office Module에서의 대응 |
| --- | --- | --- |
| MCP 표준 | MCP `2025-11-25` (하위 4버전 협상) | 공식 SDK client `1.32.2`가 `2025-11-25`로 협상 |
| 공식 SDK | `@modelcontextprotocol/sdk@1.32.2` (정확 고정) | E2E client로 그대로 사용 |
| Module SDK | `@mcpilot/sdk@0.1.0-alpha` — `defineModule`/`defineTool`은 아이덴티티 함수 | `packages/office-mcp-module/src/types.ts`의 구조 동일 타입(`OfficeMcpModule`/`OfficeToolDefinition`/`OfficeToolResult`/`OfficeExecutionContext`)으로 미러링. 런타임 의존성 없음(공개 레포는 비공개 `@mcpilot/sdk`를 설치할 수 없음) |
| `McpModule` 필드 | `{ id, name, version, tools, init?, dispose? }` | 동일. `id='office'`(`^[a-z0-9][a-z0-9_-]{1,31}$`), `version='2.0.0'`(semver) |
| `ToolDefinition` 필드 | `{ name, title?, description(1..1024), inputSchema, outputSchema?, annotations?, timeoutMs?, handler }` | 동일. `handler(input, ctx)` |
| Schema dialect | JSON Schema Draft `2020-12`, root `type:"object"`, remote `$ref` 금지, boolean subschema 금지, Ajv `strict:true` 컴파일, 스키마 ≤ 64 KiB | 124도구 전부 통과(§3) |
| ToolAnnotations | `{ title?, readOnlyHint?, destructiveHint?, idempotentHint?, openWorldHint? }` | 효과 분류에서 파생(조회 readOnly, mutation/create/delete destructive, `openWorldHint:false`) |
| 실행 컨텍스트 | `ExecutionContext { requestId, jsonRpcId, sessionId?, transport, protocolVersion?, clientInfo?, moduleId, toolName, signal, deadlineEpochMs, logger, state, session }` | `ctx.session`(세션 스코프 Map)에 문서 바인딩. `ctx.signal` 협력 취소 확인 |
| 결과 | `ToolResult { content?, structuredContent?, isError? }` — `outputSchema`가 있으면 `structuredContent` 필수·검증, `isError:true`면 harness가 `TOOL_HANDLER_ERROR`로 정규화 | 성공은 manifest `ExecutionResult` 봉투로 `structuredContent` 검증 통과. 실패는 `isError:true` + JSON content `code` |
| Transport | `startStdioTransport`(newline JSON-RPC, 줄당 1메시지, stdout 순수) · `startHttpServer`(`/mcp` 공식 SDK Streamable HTTP, loopback 기본, Bearer ≥32자, 비루프백 토큰 필수, CORS allowlist) | 둘 다 그대로 사용. 자체 transport·프레임워크 없음 |
| Registry 정책 | `TOOL_NAME_PATTERN = ^[a-zA-Z0-9_-]{1,64}$`, 대소문자 구분 유일, 자동 rename/접미사 금지, 부분 등록 금지, 실패 시 원자성 | §2의 단일 기계적 투영으로 118+6 이름 생성 |
| 모듈 생명주기 | `registerModule`/`unregisterModule`, 연결 세션에 `notifications/tools/list_changed` | 해제/재등록 E2E 확인(도구 124→0→124) |
| Harness 입력 검증 | `inputValidator`(Ajv, `useDefaults:true`, `coerceTypes:false`) → 핸들러 | 잘못된 인자는 핸들러 전 `INVALID_ARGUMENTS`(isError content) |

## 2. 충돌·제약과 처리

### 2.1 도구 이름 — 점(`.`) 금지

- PKPilot0026 함수 id는 `pptx.text.set`처럼 점을 쓰지만, frozen `MCPilot0001` `TOOL_NAME_PATTERN`은
  `calc.add` 같은 점·공백·`/`·`:`를 문서에 명시적으로 거부한다. core를 바꿀 수 없으므로 모듈이 이름을 맞춘다.
- 규칙은 **하나**다: `toolName = functionId.replaceAll('.', '_')`.
  - 118함수 전부 1:1 유일(중복 0), 최대 길이 29 ≤ 64, 패턴 만족.
  - 원본 `functionId`는 description·manifest `functionId`·결과 `meta.functionId`에 보존한다.
  - 별칭·자동 접미사·임의 개명 없음(레지스트리가 유일 생성기).
- 이 결정은 계약 문서(`CONTRACT.md §1.2`)에 기록했고 PO/B가 확인할 수 있다. 점 그대로 노출은 `MCPilot0001` core 변경 사항이다.

### 2.2 입력 스키마 봉투

- 엔진 도구는 세션 문서(`documentId`)·낙관적 잠금(`expectedRevision`)·바이트 전송(`includeDocument`)을 표현할 자리가 필요하다.
  manifest 입력 스키마를 `properties.input`에 **그대로** 중첩하고 봉투는 `documentId`(필수) + 선택 2필드만 둔다.
  → 엔진·manifest·도구 기술자 스키마가 같은 객체로 유지되며, MCPilot0001 Ajv가 봉투와 `input`을 한 번에 검증한다.
- 새 문서 바이트를 내는 `pptx.presentation.create`·`docx.document.create`는 세션 문서와 무관하므로 manifest 입력 스키마를 그대로 쓴다.

### 2.3 `isError` 결과와 도메인 오류 코드

- MCPilot0001 Harness는 핸들러가 `isError:true`를 돌려주면 protocol에서 `{ isError:true, content }`로 전달한다
  (harness `errorCode`는 `TOOL_HANDLER_ERROR`, `structuredContent`는 전달되지 않음).
- 그래서 모든 도메인 오류는 **`content[0].text`의 구조화 JSON** `{ status:'error', code, message, recoverable, documentUnchanged, details? }`로 싣는다.
  공식 SDK client는 `result.isError === true`와 `JSON.parse(content[0].text).code`로 판별한다.
- 입력 검증 실패(`INVALID_ARGUMENTS`)·미등록 도구(`-32602`)는 플랫폼이 핸들러 전에 처리한다(같은 JSON 모양이거나 MCP 오류).
- `outputSchema`는 성공 시에만 검증된다. 실패 시 `value`를 null로 넣지 않는다(`isError`라 무관하지만 봉투도 깨지지 않음).

### 2.4 세션 스코프와 격리

- `ctx.session`은 transport 세션마다 다른 `SessionScopedState` Map이다(stdio는 프로세스 수명 1개, HTTP는 세션 별).
  모듈은 이 객체를 WeakMap 키로 문서를 바인딩한다 → 같은 프로세스의 다른 HTTP 세션이 같은 `documentId`를 만지면 `SESSION_MISMATCH`.
- 모듈 전역 `documentId → 소유 세션` 맵으로 타 세션 충돌을 구분한다.

### 2.5 스키마 정적 검증 결과

- 통합 전 정적 확인: 기존 `createAgentTools` 118개 기술자의 `inputSchema`/`outputSchema`를 MCPilot0001 `SchemaStore.prepare`
  (Ajv `2020-12`, `strict:true`)로 전부(118/118) 통과.
- 최종 124도구(봉투 116 + create 2 + 생명주기 6)도 실제 `McpilotRuntime.create` 등록에서 SchemaStore 전수 컴파일을 통과했다.
- 발견·처리한 호환 이슈: 118함수 출력 스키마 `ExecutionResult`는 root `additionalProperties`가 없어 모듈 추가 필드(`tool`·`documentId`·`document`)를
  허용하지만, `value`는 성공 시에만 넣고 `error`는 실패 시에만 넣어야 각 함수별 value 스키마를 해치지 않는다.

## 3. 실호환 검증 결과 (증빙)

| 검증 | 실행 | 결과 |
| --- | --- | --- |
| SchemaStore 전수(기술자 118) | `tmp` 정적 스크립트(레지스트리 전 단계) | 118/118 ok |
| 실 Runtime 등록(124도구) | `MCPILOT_DIR=<frozen> npx tsx docs/engineering-a/wo-r20-a/tools/mcp-e2e.ts` | PASS, tools=124 |
| 공식 SDK client stdio E2E | 위 스크립트 `runStdioScenario` | 37 checks PASS (`stdio.*`, `xlsx.*`, `pptx.*`, `docx.*`, `neg.*`, `list.*`) |
| 승인 기본 거부 서버 | 위 스크립트 `runApprovalDenyScenario` | 4 checks PASS |
| Streamable HTTP(loopback+Bearer, 두 세션) | 위 스크립트 `runHttpScenario` | 5 checks PASS (무인증 401, 교차 세션 `SESSION_MISMATCH`) |
| in-process 취소·모듈 분리/재부착 | 위 스크립트 `runInProcessScenario` | 4 checks PASS |
| vitest 선택 호환 테스트 | `MCPILOT_DIR=<frozen> npx vitest run packages/office-mcp-module/test/mcpilot0001-compat.test.ts` | PASS(미설정 시 skip) |
| E2E 증빙 JSON | `docs/engineering-a/wo-r20-a/evidence/mcp-e2e-evidence.json` | 50/50 PASS, 산출물 SHA-256·파트 보존 기록 |

- 실행 환경: Node `v22.16.0` (PKPilot0026 engines `>=20.19.0`, MCPilot0001 engines `>=22`), 공식 SDK `1.32.2`.
- `mcp-e2e.ts`는 `MCPILOT_DIR` 환경 변수로만 동결 저장소 경로를 받는다 — 공개 레포에 비공개 경로·소스를 넣지 않는다.
- 증빙 JSON에는 `MCPilot0001 v0.1.0-alpha` 버전만 기록하고 비공개 저장소 커밋 SHA·소스 경로는 기록하지 않는다.

## 4. 하지 않은 것

- `MCPilot0001` core·contracts·sdk·transports 수정 없음.
- 소비자 레포(HDAI/HD2AI/CHAI/CH2AI) 수정·실연결 없음 — 각 레포 PO 별도 승인 범위(`NOT RUN`).
- 실모델(LLM) E2E 없음 — 모델 없는 표준 전송 증거만 확보.
- MCPilot0001 Platform Catalog용 포터블 모듈 아티팩트(.tgz + Module Manifest) 패키징은 하지 않았다(선택 범위).
  필요 시 같은 `McpModule` 객체를 esbuild 번들(외부 import 0)로 감싸면 플랫폼 `ModuleLoader` 계약에 그대로 실을 수 있다.
