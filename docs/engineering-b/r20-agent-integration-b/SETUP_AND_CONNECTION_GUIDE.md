# R2.0 Office MCP Module — 설치·연결 안내 (B 통합 후보, Pickle B)

> 상태: **R2.0 candidate — A 계약 정렬 완료** (`@pkpilot0026/office-mcp-module` `office@2.0.0` · 도구 manifest `1.0.0` ·
> 도구 **124개** = 엔진 118 + 생명주기 6 · digest `3e1a1373ac237578fe9afdb515e6fe841f132dab6703ec83ff613d2397ed108a`).
> 이 문서의 경로·토큰 예시는 합성 placeholder이며 실제 키·비밀·비공개 경로를 포함하지 않는다.
> 소비자 레포(`HDAI/HD2AI`, `CHAI/CH2AI`) 실등록은 **NOT RUN**이다. 정본 계약은
> `docs/engineering-a/wo-r20-a/CONTRACT.md` · `CLIENT_CONNECTION_GUIDE.md`다.

## 1. 원칙

- **Standalone이 먼저다.** MCP 연동을 켜지 않으면 Workbench/Desktop/정적 Web 빌드는 MCP·네트워크 없이 R1.3과
  똑같이 동작한다(오프라인). MCP는 **독립적으로 부착/해제 가능한 선택 모듈**이다.
- **동일 엔진.** MCP 도구는 사람이 쓰는 Workbench와 같은 Office Common Engine·같은 함수 계약을 호출한다.
- **경계.** 브라우저 단독 빌드는 셸 명령·로컬 서버·임시 파일 접근을 시도하지 않는다. 모듈 실행(`createOfficeMcpModule`
  조립·workspace 등록·승인 훅·transport)은 **네이티브 호스트**(Desktop/Server)만 소유한다.
- **권한(A 정본 `policy.ts`)**: `read`/`validate`/`session` → `allow`(31) · `mutation`/`create` → `ask`(82, host 승인 훅) ·
  `delete` → `deny`(11) · `external-send`/미등록 → `deny`. 승인 재정의(`permissions: { [toolName]: … }`)는 host 코드만 소유한다.

## 2. Workbench에서 켜기 (선택 UI)

1. Workbench 헤더 오른쪽 `⋯ 더보기` → **MCP 연동…** (`data-testid="mcp-settings-open"`).
2. 패널이 열리면 기본은 **꺼짐**이다 — 독립 실행은 MCP 없이 그대로다.
3. **MCP 연동** 스위치(`mcp-toggle`)를 켠다.
   - **브라우저 단독 빌드**: `네이티브 호스트 없음 — 브라우저 단독 실행` 배지와 "브라우저 단독 빌드는 셸 명령이나
     로컬 서버를 실행하지 않습니다…" 안내만 나오고, 등록·연결·파일 등록 버튼은 모두 비활성이다(`NATIVE_HOST_REQUIRED`).
   - **네이티브 호스트가 주입된 경우**: 호스트 이름·버전이 표시되고 상태를 읽어 온다.
4. 켜짐/꺼짐 선택은 `localStorage`의 `pkpilot0026.mcp.enabled`에 남는다(기본 꺼짐).

### 패널에 보이는 것

| 구역 | testid | 내용 |
| --- | --- | --- |
| 연동 | `mcp-toggle` · `mcp-enable-note` · `mcp-host-status` · `mcp-native-only-note` | 켜기/끄기, 네이티브 호스트 유무 |
| 모듈 | `mcp-module-state` · `mcp-module-toolcount` · `mcp-register` · `mcp-unregister` · `mcp-refresh` | 모듈 등록/해제/상태 새로고침 (`NOT_REGISTERED`…`ACTIVE`…`REJECTED`), 모듈 `office@2.0.0` |
| 연결 | `mcp-connection-state` · `mcp-connection-generation` · `mcp-connection-error` · `mcp-connect` · `mcp-reconnect` · `mcp-cancel` | 연결/재연결(세대 증가)/취소, 호스트 오류 코드·메시지(+`문서 무변경`) |
| 파일 등록 | `mcp-current-file` · `mcp-register-file` · `mcp-file-list` | 현재 열린 문서의 `documentId`·`revision`·`originalDigest` 참조만(경로·문서 바이트 미전달) |
| 피드백 | `mcp-feedback[data-kind][data-code]` | info/ok/warn/error + 코드(`NATIVE_HOST_REQUIRED`, `MCP_OFF`, 모듈/플랫폼 오류 코드) |
| manifest·권한 | `mcp-tool-count` 124 · `mcp-engine-count` 118 · `mcp-lifecycle-count` 6 · `mcp-format-counts` · `mcp-perm-allow/ask/deny` 31/82/11 · `mcp-tool-<name>` | A 레지스트리 정본(`officeToolListJson`) 그대로. 행 `data-permission`·`data-effect`·`data-kind`·`data-function-id`(원본 함수 id) |

## 3. 네이티브 호스트 브리지 계약 (B)

> **R2.0 P1-1 후속(별도 브랜치 `feat/r20-fix-b-native-host`)** — 이 계약은 이제 실제 Desktop 호스트가 제공한다:
> Tauri `mcp_host_call`/`pkpilot-mcp-host-event` → 호스트 sidecar(`apps/desktop/host/office-mcp-host.ts`) →
> 실제 MCP child process(stdin/stdout MCP transport 또는 loopback+Bearer HTTP). 승인은 실제 UI 승인 상자로 묻는다.
> 자세한 구조·프로토콜·검증은 `docs/engineering-b/r20-p1-1-native-host/README.md`. 아래 계약 설명은 R2.0 B 통합 시점 기준이다.
> **설치 가능한 제품 경계**(선택 모듈 독립 배포 아티팩트 · 기본 탐색 경로 · 상태 코드)는 `docs/engineering-b/r20-install-boundary/README.md` 참조 —
> 최종 사용자는 `hd2lab-office-mcp-module-2.0.0.tar.gz` 압축 해제 후 `node cli/office-mcp-module.mjs install|verify|uninstall`(개발자 `npm run pack:mcp-module`).

호스트(Desktop 셸/서버 프로세스)가 WebView 전역에 `OfficeMcpHostBridge` 모양의 객체를 주입한다:

```js
window.__PKPILOT_MCP_HOST__ = {
  kind: 'native',
  name: 'HD2Lab Office Desktop Host',
  version: '0.0.0-candidate',
  status(), registerModule(), unregisterModule(),
  connect(), reconnect(), cancel(), registerFile(request),
};
// 각 메서드는 McpHostStatus를 resolve, 실패는 { code, message, recoverable?, documentUnchanged? } 오류로 reject
// McpHostStatus = { host:{name,version},
//                   module:{moduleId:'office',name,version:'2.0.0',state,toolCount,registeredAt},
//                   connection:{serverId,state,generation,lastError}, files:[{fileId,fileName,byteLength,revision,originalDigest}] }
// registerFile(request) — request = { documentId, fileName, byteLength, revision, originalDigest }  (경로·문서 바이트 없음)
```

- 모양이 어긋나면 Workbench는 브리지를 **무시**하고 브라우저 단독으로 동작한다(`lib/mcp/host.ts`).
- 호스트 구현은 A 모듈을 이렇게 조립한다: `createOfficeMcpModule({ workspaces:[{id,root}], approval, permissions? })` →
  `MCPilot0001` Runtime `modules` → stdio(`docs/engineering-a/wo-r20-a/tools/office-mcp-stdio-server.ts`) 또는
  loopback+Bearer HTTP(`office-mcp-http-server.ts`). 승인 훅 `approval(request)`가 `true`일 때만 `ask` 도구가 실행된다.
- 오류는 A 봉투와 같은 코드(`PERMISSION_DENIED`·`APPROVAL_REQUIRED`·`WORKSPACE_NOT_FOUND`·`PATH_OUTSIDE_WORKSPACE`·
  `FILE_NOT_FOUND`·`FILE_EXISTS`·`UNSUPPORTED_FORMAT`·`DOCUMENT_NOT_FOUND`·`DOCUMENT_EXISTS`·`SESSION_MISMATCH`·
  `REVISION_REQUIRED`·`EXTERNAL_MODIFICATION`·`SAVE_FAILED`·`TOOL_CANCELLED`, 엔진 `COMMON_ERROR_CODES`,
  플랫폼 `TOOL_NOT_ALLOWED`·`SESSION_EXPIRED`·`UNAUTHORIZED` 등)를 그대로 패널에 표시한다.

## 4. MCP client로 연결하기

소비자(`HDAI/HD2AI`, `CHAI/CH2AI`)는 **기존 MCP client 기능**으로 Office 서버를 등록·발견·실행한다.
정본 절차는 A `docs/engineering-a/wo-r20-a/CLIENT_CONNECTION_GUIDE.md` §2다. 요약:

1. 서버 실행(host 책임) — 로컬 stdio 우선(`OFFICE_MCP_APPROVE`는 데모용, 제품 host는 `approval` 훅).
2. `initialize`(프로토콜 `2025-11-25`) → `tools/list` — **124도구**(엔진 118 + 생명주기 6).
   이름은 `functionId.replaceAll('.', '_')` 투영(`pptx.text.set` → `pptx_text_set`), 원본은 description·`meta.functionId`.
3. `tools/call` — `office_document_open`/`create`로 `documentId`·`revision` 확보 → 엔진 도구는 `{ documentId, input, expectedRevision? }` 봉투 →
   `office_document_validate` → `office_document_save`(`expectedRevision` 필수) → `office_document_close` → 재개방.
4. `ask` 도구는 host 승인이 필요하며 없으면 `APPROVAL_REQUIRED`. `delete` 11도구는 기본 `deny`(`PERMISSION_DENIED`).
5. 실패는 항상 `isError:true` + JSON `{ status:'error', code, message, recoverable, documentUnchanged, details? }` — `code`로 분기.

`@mcpilot/client`의 `AgentMcpClient({ identity, servers, allowlist })`로 붙는 소비자는
`servers: [{ id:'office', transport:'stdio', command, args }]`(또는 `transport:'http', url:'http://127.0.0.1:<port>/mcp'` + Bearer provider) +
`allowlist: [{ serverId:'office', name:'<tools/list에서 읽은 이름>' }]`를 쓴다(빈 allowlist = 호출 권한 없음).

### 소비자 레포 예시 파일

- `client-config-examples/hdai-hd2ai.client-config.example.json` — A `mcpServers` 형식(기존 MCP client 등록용)
- `client-config-examples/chai-ch2ai.client-config.example.json`
- `client-config-examples/office-module.manifest.example.json` — A 모듈 manifest 값(`office@2.0.0`, 도구 manifest `1.0.0`)
- `client-config-examples/README.md` — 호환 후보·불일치·절차·NOT RUN

## 5. 소비자 레포 적용 절차 (각 레포 PO 승인 필요)

1. 각 레포 PO가 변경을 승인한다 — 이 저장소(PKPilot0026)에서는 소비자 레포를 수정하지 않는다.
2. 승인된 테스트 환경에서만 서버 엔트리·workspace 경로를 실제 값으로 치환한다(비밀·토큰은 환경/비밀 저장소).
3. `connect(serverId)` → `listTools(serverId)`로 도구 124개를 확인 → `allowlist`에 `{ serverId, name }`을 명시한다.
4. `callTool`로 조회(`allow`)부터 실행하고, 변경(`ask`)은 host 승인 흐름으로 확인한다. 삭제는 기본 거부다.
5. 실측 결과(도구 목록 digest `3e1a1373…`·호출 결과·저장/재개방 digest)를 레포에 기록한다. 실행하지 못한 항목은 `NOT RUN`으로 남긴다.

## 6. 알려진 제약 / NOT RUN

- 실제 네이티브 호스트 브리지 구현·Desktop GUI 실행 **NOT RUN**(E2E는 테스트 더블로 B UI 경로만 검증).
- `HDAI/HD2AI`, `CHAI/CH2AI` 등록·발견·실행 **NOT RUN**.
- 실모델(LLM) E2E **NOT RUN**.
