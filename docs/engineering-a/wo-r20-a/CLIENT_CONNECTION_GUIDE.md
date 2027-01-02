# R2.0 Office MCP — Client 연결 가이드 (HDAI/HD2AI · CHAI/CH2AI)

이 문서는 기존 MCP client 기능으로 Office MCP Module을 **등록 → 발견 → 실행**하는 인터페이스 안내다.
소비자 레포(HDAI/HD2AI/CHAI/CH2AI) 변경은 각 레포 PO의 별도 승인 범위이므로 이번 A에서는 수정하지 않았다
(**소비자 실연결/실모델 E2E = `NOT RUN`**). 아래는 A가 실제로 검증한 표준 MCP client 경로 그대로다.

## 1. 서버 실행 (host 책임)

Office MCP는 **선택 모듈**이다. `MCPilot0001` frozen Runtime에 `office` 모듈을 등록한 서버를 host(Desktop/Native/서버 프로세스)가 띄운다.

### 1.1 로컬 stdio (기본)

```bash
MCPILOT_DIR=/absolute/path/to/MCPilot0001 \
OFFICE_MCP_WORKSPACE=/absolute/path/to/allowed/workspace \
OFFICE_MCP_WORKSPACE_ID=ws \
OFFICE_MCP_APPROVE=allow \        # host 승인 정책. 생략 시 ask 도구는 전부 거부(APPROVAL_REQUIRED)
npx tsx docs/engineering-a/wo-r20-a/tools/office-mcp-stdio-server.ts
```

- stdout은 MCP 프로토콜(newline-delimited JSON-RPC) 전용, 로그는 stderr.
- `OFFICE_MCP_APPROVE=allow`는 데모/시험용 host 정책이다. 실제 제품 host는 `createOfficeMcpModule({ approval })`로
  사용자 승인 UI와 연결한다(`CONTRACT.md §2`).

### 1.2 Streamable HTTP (loopback + Bearer)

```bash
MCPILOT_DIR=/absolute/path/to/MCPilot0001 \
OFFICE_MCP_WORKSPACE=/absolute/path/to/allowed/workspace \
MCPILOT_AUTH_TOKEN=<32자 이상 토큰> MCPILOT_PORT=0 \
OFFICE_MCP_APPROVE=allow \
npx tsx docs/engineering-a/wo-r20-a/tools/office-mcp-http-server.ts
# stderr: [office-mcp-http] ready url=http://127.0.0.1:<port>/mcp ...
```

- 엔드포인트 `POST /mcp`(공식 SDK Streamable HTTP). `Authorization: Bearer <token>` 필수 — 무인증 요청은 401.
- `127.0.0.1` 루프백 전용. 비루프백 바인딩·원격 허용은 토큰 없이 기동 거부된다. 공개 무인증 서버 경로는 없다.

### 1.3 최소 client 설정 예시

`docs/engineering-a/wo-r20-a/examples/office-mcp.client-config.example.json`:

```json
{
  "mcpServers": {
    "pkpilot-office": {
      "transport": "stdio",
      "command": "npx",
      "args": ["tsx", "docs/engineering-a/wo-r20-a/tools/office-mcp-stdio-server.ts"],
      "env": {
        "MCPILOT_DIR": "<absolute path to MCPilot0001 checkout>",
        "OFFICE_MCP_WORKSPACE": "<absolute path to allowed workspace>",
        "OFFICE_MCP_WORKSPACE_ID": "ws",
        "OFFICE_MCP_APPROVE": "deny"
      }
    }
  }
}
```

- 값은 전부 환경변수/로컬 경로 자리표시자다. **키·토큰·운영 데이터·비공개 SDK 소스는 공개 레포에 넣지 않는다.**
- HTTP로 붙일 때: `transport: "streamable-http"`, `url: "http://127.0.0.1:<port>/mcp"`, 헤더 `Authorization: Bearer <env 토큰>`.

## 2. 등록 · 발견 · 실행 흐름 (표준 MCP)

1. **initialize** — 프로토콜 `2025-11-25` 협상(공식 SDK `1.32.2`). 서버 정보 `MCPilot0001 0.1.0-alpha`.
2. **tools/list** — **124도구**(엔진 118 + 생명주기 6). 각 도구는 `{ name, title?, description, inputSchema, outputSchema?, annotations }`.
   - 이름 규칙: `pptx.text.set` → `pptx_text_set` (`.` → `_` 단일 기계 투영). 원본 id는 description/결과 `meta.functionId`에 있다.
   - `annotations`: 조회 `readOnlyHint:true`, mutation/생성/삭제 `destructiveHint:true`, `openWorldHint:false`.
3. **tools/call** — 문서 생명주기 도구로 시작한다.

```jsonc
// 1) 문서 열기 또는 생성 (조회=allow, 생성=ask)
{ "name": "office_document_open", "arguments": { "workspaceId": "ws", "path": "reports/q1.xlsx", "documentId": "xlsx-1" } }
{ "name": "office_document_create", "arguments": {
    "workspaceId": "ws", "path": "reports/q1.xlsx", "format": "xlsx", "documentId": "xlsx-1",
    "spec": { "sheets": [{ "name": "Data", "rows": [["Item","Qty"],["A",1]] }] }
} }
// 응답 structuredContent.document = { documentId, fileRef, workspaceId, path, format, revision, originalDigest, savedDigest, byteLength, dirty }

// 2) 조회/편집 — 엔진 도구는 { documentId, input, expectedRevision? } 봉투
{ "name": "xlsx_sheet_read", "arguments": { "documentId": "xlsx-1", "input": { "sheet": "Data" } } }
{ "name": "xlsx_cell_set",   "arguments": { "documentId": "xlsx-1", "expectedRevision": "<document.revision>",
    "input": { "sheet": "Data", "address": "B2", "value": { "kind": "number", "value": 42 } } } }
// 응답 structuredContent = { ok:true, value, meta:{ functionId, functionVersion, documentType, revisionBefore, revisionAfter, changedParts }, tool, documentId }

// 3) 검증 → 저장 → 닫기 → 재개방
{ "name": "office_document_validate", "arguments": { "documentId": "xlsx-1" } }
{ "name": "office_document_save", "arguments": { "documentId": "xlsx-1", "expectedRevision": "<meta.revisionAfter>" } }
{ "name": "office_document_close", "arguments": { "documentId": "xlsx-1" } }
{ "name": "office_document_open", "arguments": { "workspaceId": "ws", "path": "reports/q1.xlsx", "documentId": "xlsx-2" } }
```

- **새 문서 바이트만 필요하면** `pptx_presentation_create`(`{title, slides?}`) / `docx_document_create`(`{title, paragraphs?}`)가
  `{ format, bytes(base64), byteLength, sha256 }`를 돌려준다(파일 쓰기 없음, ask).
- **XLSX 생성**은 엔진에 `*.document.create` 함수가 없어서 생명주기 `office_document_create`(`format:'xlsx'`)로 기존
  `createWorkbook` + `writeXlsxBrowser`를 쓴다.

## 3. 권한 · 승인 · 오류 처리 (client가 알아야 할 것)

- `allow`(조회/검증/닫기)는 승인 없이 실행된다.
- `ask`(mutation·생성·저장)는 host 승인 훅이 `true`를 줄 때만 실행된다. 승인 없으면 `APPROVAL_REQUIRED`.
  client는 이 코드를 받으면 host 승인 흐름으로 안내한다.
- `delete` 11도구는 기본 `deny` → `PERMISSION_DENIED`. host가 명시적으로 권한을 재정의하지 않는 한 실행되지 않는다.
  `*_batch_execute`/`*_transaction_apply`의 하위 `functionId`도 같은 정책 검사를 받는다.
- mutation·저장은 `expectedRevision` 필수(`REVISION_REQUIRED`). 현재 revision과 다르면 `STALE_REVISION` —
  문서를 다시 조회해 새 revision으로 재시도한다.
- 모든 도메인 오류는 `result.isError === true`이고 `content[0].text`가 JSON
  `{ status:'error', code, message, recoverable, documentUnchanged, details? }`다. `code`로 분기한다.
- 미등록 도구는 JSON-RPC `-32602`(Unknown tool), 스키마 위반 인자는 `isError` + `INVALID_ARGUMENTS`.
- `office_document_open`은 해당 세션에 문서를 바인딩한다. **다른 세션(MCP 세션 ID가 다름)은 그 `documentId`를 거부**한다(`SESSION_MISMATCH`).

## 4. 소비자 client별 상태

| client | 등록/발견/실행 인터페이스 | 실측 상태 |
| --- | --- | --- |
| 공식 MCP SDK client `1.32.2` | 위 §2 그대로(stdio·Streamable HTTP) | **TESTED PASS** — E2E 50/50 |
| HDAI / HD2AI | 기존 MCP client의 stdio 서버 등록으로 `office` 도구 발견·호출 가능(설정 예시 §1.3) | **NOT RUN** — 소비자 레포 변경·실환경 키/승인 필요(각 레포 PO 승인) |
| CHAI / CH2AI | 동일 | **NOT RUN** — 동일 |

- `MCPilot0001` `v0.1.0-alpha`가 HDAI의 Reference Server로 지정되어 있으므로, 호환 후보는
  `MCPilot0001 v0.1.0-alpha` + `@modelcontextprotocol/sdk@1.32.2` + 이 Office 모듈 `office@2.0.0` 조합이다.
- 소비자 실연결은 승인된 테스트 환경에서 각 레포 PO가 키·레포 변경을 승인한 뒤 진행한다.
  모델 없는 표준 전송 증거(이번 A E2E)와 실모델 E2E는 구분해 기록한다(실모델 = `NOT RUN`).
