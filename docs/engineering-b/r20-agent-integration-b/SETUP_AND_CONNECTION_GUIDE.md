# R2.0 Office MCP Module — 설치·연결 안내 (B 후보, Pickle B)

> 상태: **R2.0 candidate · A 계약 확정 전**. 이 문서의 명칭·경로·예시는 합성 placeholder이며 실제 키·비밀·비공개
> 경로를 포함하지 않는다. 소비자 레포(`HDAI/HD2AI`, `CHAI/CH2AI`) 실등록은 **NOT RUN**이다.

## 1. 원칙

- **Standalone이 먼저다.** MCP 연동을 켜지 않으면 Workbench/Desktop/정적 Web 빌드는 MCP·네트워크 없이 R1.3과
  똑같이 동작한다(오프라인). MCP는 **독립적으로 부착/해제 가능한 선택 모듈**이다.
- **동일 엔진.** MCP 도구는 사람이 쓰는 Workbench와 같은 Office Common Engine·같은 함수 계약을 호출한다.
  별도 Office 엔진·에이전트·플래너·LLM·게이트웨이를 만들지 않는다.
- **경계.** 브라우저 단독 빌드는 셸 명령·로컬 서버·임의 파일 접근을 시도하지 않는다. 모듈 실행·transport·파일 접근은
  **네이티브 호스트**(데스크톱 셸/승인된 host)만 한다.
- **권한.** 조회·검증 `allow` · 문서 변경 `ask` · 삭제(`delete`/`remove`)·외부 전송·미등록 capability `deny`(기본).
  MCP 자체가 호스트 승인을 우회하거나 권한을 넓히지 않는다. 최종 정책은 A가 확정한다.

## 2. Workbench에서 켜기 (선택 UI)

1. Workbench 헤더 오른쪽 `⋯ 더보기` → **MCP 연동…** (`data-testid="mcp-settings-open"`).
2. 패널이 열리면 기본은 **꺼짐**이다 — 독립 실행은 MCP 없이 그대로다.
3. **MCP 연동** 스위치(`mcp-toggle`)를 켠다.
   - **브라우저 단독 빌드**: `네이티브 호스트 없음 — 브라우저 단독 실행` 배지와 함께 "브라우저 단독 빌드는 셸 명령이나
     로컬 서버를 실행하지 않습니다…" 안내만 나오고, 등록·연결·파일 등록 버튼은 모두 비활성이다.
   - **네이티브 호스트가 주입된 경우**: 호스트 이름·버전이 표시되고 상태를 읽어 온다.
4. 켜짐/꺼짐 선택은 `localStorage`의 `pkpilot0026.mcp.enabled`에 남는다(기본 꺼짐).

### 패널에 보이는 것

| 구역 | testid | 내용 |
| --- | --- | --- |
| 연동 | `mcp-toggle` · `mcp-enable-note` · `mcp-host-status` · `mcp-native-only-note` | 켜기/끄기, 네이티브 호스트 유무 |
| 모듈 | `mcp-module-state` · `mcp-module-toolcount` · `mcp-register` · `mcp-unregister` · `mcp-refresh` | 모듈 등록/해제/상태 새로고침 (`NOT_REGISTERED`…`ACTIVE`…`REJECTED`) |
| 연결 | `mcp-connection-state` · `mcp-connection-generation` · `mcp-connection-error` · `mcp-connect` · `mcp-reconnect` · `mcp-cancel` | 연결/재연결(세대 증가)/취소, 호스트 오류 코드·메시지 |
| 파일 등록 | `mcp-current-file` · `mcp-register-file` · `mcp-file-list` | 현재 열린 문서만 등록 후보(documentId·revision·digest 참조만, 경로·문서 바이트 미전달) |
| 피드백 | `mcp-feedback[data-kind][data-code]` | info/ok/warn/error + 코드(`NATIVE_HOST_REQUIRED`, `MCP_OFF`, 호스트 코드) |
| manifest·권한 | `mcp-tool-count` · `mcp-format-counts` · `mcp-perm-allow/ask/deny` · `mcp-tool-<name>` | `adapters/mcp` 기술자 118함수 + 도구별 권한(allow 25 · ask 83 · deny 10, 근거는 행 `title`) |

## 3. 네이티브 호스트 브리지 계약 (B 후보)

데스크톱 셸(또는 승인된 네이티브 호스트)이 WebView 전역에 `OfficeMcpHostBridge` 모양의 객체를 주입한다:

```js
window.__PKPILOT_MCP_HOST__ = {
  kind: 'native',
  name: 'HD2Lab Office Desktop Host',
  version: '0.0.0-candidate',
  status(), registerModule(), unregisterModule(),
  connect(), reconnect(), cancel(), registerFile(request),
};
// 각 메서드는 McpHostStatus를 resolve, 실패는 { code, message } 오류로 reject
// McpHostStatus = { host:{name,version}, module:{moduleId,name,version,state,toolCount,registeredAt},
//                   connection:{serverId,state,generation,lastError}, files:[{fileId,fileName,byteLength,digest}] }
// registerFile(request) — request = { documentId, fileName, byteLength, revision, digest }  (파일 경로·문서 바이트 없음)
```

- 모양이 어긋나면 Workbench는 브리지를 **무시**하고 브라우저 단독으로 동작한다(`lib/mcp/host.ts`).
- 실제 stdio/Streamable HTTP transport, MCPilot0001 플랫폼 등록(`tools/list`·`notifications/tools/list_changed`),
  파일 승인·세션/리비전/digest 검증은 **호스트 쪽 구현**(A 확정 계약)이다.
- 이 계약은 A의 확정 계약이 오면 `lib/mcp/contract.ts` · `host.ts`에서 교체한다.

## 4. MCP client로 연결하기 (MCPilot0001 동결 SDK 기준)

소비자(예: `HDAI/HD2AI`, `CHAI/CH2AI`)는 **기존 MCP client 기능**으로 Office 서버를 등록·발견·실행한다.
동결된 `@mcpilot/client`의 `AgentMcpClient` 설정 모양은 다음과 같다(합성 예시 — 실제 값 아님):

```ts
import { AgentMcpClient } from '@mcpilot/client';

const client = new AgentMcpClient({
  identity: { name: 'example-agent', version: '0.0.0-example' },
  servers: [{
    id: 'office',
    transport: 'stdio',
    command: process.execPath,
    args: ['<MCPILOT_SERVER_ENTRY>', '--stdio', '--no-http'],   // 승인된 로컬 stdio 서버만
  }],
  allowlist: [
    // { serverId: 'office', name: '<OFFICE_TOOL_NAME_FROM_TOOLS_LIST>' }
  ],
});
await client.connect('office');
const tools = client.listTools('office');   // tools/list — Office 도구 목록
```

- `stdio`가 우선이다. Streamable HTTP는 승인된 기존 플랫폼에서만 사용하며 **공개 무인증 서버를 열지 않는다**
  (루프백 또는 HTTPS + 자격 증명 provider).
- 자격 증명·환경 변수는 JSON이 아니라 코드의 provider(`environment`/`bearerToken`)로 공급하고, 값은 비밀 저장소나
  런타임 환경에서만 읽는다. 공개 레포에 키·운영 데이터·비공개 SDK 소스를 넣지 않는다.
- `allowlist`는 비우면 아무 도구도 허용되지 않는다(빈 목록 = 호출 권한 없음).

### 소비자 레포 예시 파일

- `client-config-examples/hdai-hd2ai.client-config.example.json`
- `client-config-examples/chai-ch2ai.client-config.example.json`
- `client-config-examples/office-module.manifest.example.json`
- `client-config-examples/README.md`

> 예시의 도구 이름은 placeholder다. A 예상 계약(코멘트 8027850871)은 `functionId`의 `.` → `_` **단일 기계적 투영**
> (`pptx.text.set` → `pptx_text_set`)과 원본 ID 보존을 제시했고, B 패널은 이 투영으로 이름을 보여 준다(1:1·충돌 0).
> 동결 MCPilot0001의 도구 이름 규칙은 `^[a-zA-Z0-9_-]{1,64}$`(점 거부)이므로, 최종 이름은 서버의 실제 `tools/list`
> 결과에서 읽어 allowlist에 넣는다. 모듈 생명주기 도구(open/create/save/close/status)는 A 모듈 도구 목록에서 확인한다.

## 5. 소비자 레포 적용 절차 (각 레포 PO 승인 필요)

1. 각 레포 PO가 변경을 승인한다 — 이 저장소(PKPilot0026)에서는 소비자 레포를 수정하지 않는다.
2. 승인된 테스트 환경에서만 서버 엔트리·모듈 아티팩트 경로를 실제 값으로 치환한다(비밀은 환경/비밀 저장소).
3. `connect(serverId)` → `listTools(serverId)`로 도구를 확인 → `allowlist`에 `{ serverId, name }`을 명시한다.
4. `callTool`로 조회/검증 도구부터 실행해 결과·권한(allow/ask/deny) 동작을 확인한다.
5. 실측 결과(도구 목록 digest·호출 결과·저장/재개방 digest)를 레포에 기록한다. 실행하지 못한 항목은 `NOT RUN`으로 남긴다.

## 6. 알려진 제약 / NOT RUN

- 실제 `@mcpilot/client`·MCP 서버·Office Module 패키지가 이 후보와 함께 실행된 적은 없다(**NOT RUN**).
- `HDAI/HD2AI`, `CHAI/CH2AI` 등록·발견·실행 **NOT RUN**.
- 데스크톱(Tauri) 호스트 브리지 구현·GUI 실행 **NOT RUN**.
