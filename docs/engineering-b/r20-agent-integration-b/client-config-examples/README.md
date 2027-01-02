# R2.0 client config examples — `HDAI/HD2AI` · `CHAI/CH2AI` (candidate, NOT RUN)

> **합성 placeholder만 있다.** 실제 경로·키·비밀·운영 데이터·비공개 SDK 소스 없음.
> 소비자 레포(`HDAI/HD2AI`, `CHAI/CH2AI`)는 **접근·수정·실등록·실행 모두 NOT RUN**이다.
> 소비자 레포 변경은 각 레포 PO의 별도 승인으로 제한된다(이 저장소는 소비자 레포를 건드리지 않는다).
> 정본 연결 안내: `docs/engineering-a/wo-r20-a/CLIENT_CONNECTION_GUIDE.md`.

## 파일

| 파일 | 용도 |
| --- | --- |
| `hdai-hd2ai.client-config.example.json` | `HDAI/HD2AI`용 최소 MCP client 설정 예시 — A `mcpServers` 형식(stdio, `office@2.0.0`) |
| `chai-ch2ai.client-config.example.json` | `CHAI/CH2AI`용 최소 MCP client 설정 예시 |
| `office-module.manifest.example.json` | A 계약 정렬 모듈 식별자(`office@2.0.0`, 도구 124, digest `3e1a1373…`, 기본 권한 31/82/11) |

## 정확한 호환 후보 (A 확정 계약)

- 모듈: `@pkpilot0026/office-mcp-module` — `office` · `Office Standalone` · **`2.0.0`** · 도구 manifest `1.0.0`
- 도구: **124개** = 엔진 118 (`pptx 51 · docx 42 · xlsx 25`) + 생명주기 6 (`office_document_open/create/validate/save/close/list`)
  - 이름: `functionId.replaceAll('.', '_')` 단일 기계적 투영(`pptx.text.set` → `pptx_text_set`), 원본은 description·`meta.functionId`
  - 도구 목록 digest: `3e1a1373ac237578fe9afdb515e6fe841f132dab6703ec83ff613d2397ed108a`
- 권한(기본): `read`/`validate`/`session` → `allow` 31 · `mutation`/`create` → `ask` 82 · `delete` → `deny` 11 · `external-send`/미등록 → `deny`
- 전송: 로컬 `stdio` 우선(`docs/engineering-a/wo-r20-a/tools/office-mcp-stdio-server.ts`), Streamable HTTP는 loopback + Bearer(≥ 32자)
  (`docs/engineering-a/wo-r20-a/tools/office-mcp-http-server.ts`)만 — 공개 무인증 서버 없음
- 클라이언트 호환: frozen `MCPilot0001 v0.1.0-alpha` Runtime/Transport + 공식 MCP SDK `1.32.2`
  (`@mcpilot/client` `AgentMcpClient({ identity, servers, allowlist })`도 같은 `servers`/`allowlist` 모양으로 연결 가능)
- 오류 봉투: `isError:true` + `content[0].text` JSON `{ status:'error', code, message, recoverable, documentUnchanged, details? }`

## client가 알아야 할 흐름

1. `initialize` → `tools/list`(124도구) → `office_document_open`/`office_document_create`로 `documentId`·`revision` 확보.
2. 엔진 도구 호출은 `{ documentId, input, expectedRevision? }` 봉투. `mutation`/`save`는 `expectedRevision` 필수(`REVISION_REQUIRED`),
   현재 revision과 다르면 `STALE_REVISION`(문서 무변경).
3. `ask` 도구는 host 승인 훅이 `true`일 때만 실행, 아니면 `APPROVAL_REQUIRED`. `delete` 11도구는 기본 `PERMISSION_DENIED`.
4. `office_document_validate` → `office_document_save` → `office_document_close` → 재개방(`office_document_open`).
5. `office_document_open`은 세션에 문서를 바인딩한다 — 다른 MCP 세션의 `documentId`는 `SESSION_MISMATCH`.

## 적용 절차

1. 각 레포 PO 승인 → 승인된 테스트 환경에서만 placeholder 치환(비밀·토큰은 환경/비밀 저장소).
2. `client.connect('office')` → `client.listTools('office')`로 124개 도구 확인 → `allowlist`에 `{ serverId, name }` 명시.
3. `callTool`로 조회(`allow`)부터 확인, `ask` 도구는 host 승인 흐름으로 확인.
4. 결과(도구 목록 digest·호출 결과·저장/재개방 digest)를 기록하고, 실행하지 못한 항목은 `NOT RUN`으로 남긴다.

## NOT RUN

- `HDAI/HD2AI`, `CHAI/CH2AI`에서의 실제 등록·발견·실행.
- B Workbench UI ↔ 실제 네이티브 호스트 ↔ 실제 MCP 서버 완주(E2E는 테스트 더블).
- 실제 키·자격 증명을 사용한 어떤 호출도 하지 않았다.
