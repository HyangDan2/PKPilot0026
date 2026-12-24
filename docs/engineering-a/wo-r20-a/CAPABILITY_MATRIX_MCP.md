# R2.0 Office MCP — Capability Matrix (Pickle A 제출)

- 기준: PKPilot0026 Contract **v1.3.0** · base `0dcfe41b7988d103f5c2c659e2641f512c54e936` (R1.3 Closure)
- 모듈: `@pkpilot0026/office-mcp-module` `office@2.0.0` · 도구 manifest v1.0.0 · **124도구** (엔진 118 + 생명주기 6)
- 도구 목록 다이제스트: `3e1a1373ac237578fe9afdb515e6fe841f132dab6703ec83ff613d2397ed108a`

## 1. 형식 · 기능 매트릭스

| 구분 | 도구 수 | read | validate | mutation | create | delete | session |
| --- | --- | --- | --- | --- | --- | --- | --- |
| PPTX | 51 | 12 | 0 | 35 | 1 | 3 | 0 |
| DOCX | 42 | 11 | 0 | 26 | 1 | 4 | 0 |
| XLSX | 25 | 4 | 0 | 17 | 0 | 4 | 0 |
| lifecycle (모듈 도구) | 6 | 2 | 1 | 1 | 1 | 0 | 1 |
| **합계** | **124** | **29** | **1** | **79** | **3** | **11** | **1** |

| 능력 | XLSX | PPTX | DOCX | 근거 |
| --- | --- | --- | --- | --- |
| 열기(OPC 검증) | ✔ | ✔ | ✔ | `office_document_open` → `XlsxDocument`·`PptxDocument`·`DocxDocument` |
| 새 문서 생성 | ✔ | ✔ | ✔ | `office_document_create` → 기존 `createWorkbook+writeXlsxBrowser`·`createPptx`·`createDocx` |
| 읽기 / 조회 | ✔ | ✔ | ✔ | read 효과 27함수 |
| 부분 수정 | ✔ | ✔ | ✔ | mutation 효과 78함수 |
| 구조 검증 | ✔ | ✔ | ✔ | `office_document_validate`(`session.inspect().validation`) |
| 저장 / 재개방 | ✔ | ✔ | ✔ | `office_document_save`(원자적 temp+rename) → `office_document_open` |
| 비대상 파트 보존 | ✔ | ✔ | ✔ | `meta.changedParts` + E2E 파트 해시 비교(`evidence/mcp-e2e-evidence.json`) |
| 삭제(기본 deny) | ✔ | ✔ | ✔ | delete 효과 11함수 — host 재정의 없이는 거부 |

## 2. 권한 정책 매트릭스

| 효과 | 기본 권한 | 실행 조건 | 해당 도구 수 |
| --- | --- | --- | --- |
| `read` | `allow` | 승인 없이 실행 | 29 |
| `validate` | `allow` | 승인 없이 실행 | 1 |
| `session` | `allow` | 승인 없이 실행(`office_document_close`) | 1 |
| `mutation` | `ask` | host 승인 훅 `true` + `expectedRevision` 필수 | 79 |
| `create` | `ask` | host 승인 훅 `true` | 3 |
| `delete` | `deny` | host가 `permissions`로 명시 재정의한 경우에만 ask/allow | 11 |
| `external-send` / 미등록 | `deny` | 노출 없음(항상 거부) | 0 |

- 배치·트랜잭션 하위 명령(`operations[].functionId`, `transaction.apply.functionId`)도 같은 표로 검사한다. 삭제·미등록 하위 명령이 하나라도 있으면 상위 도구 전체가 `PERMISSION_DENIED`다.
- MCP 도구 인자로 권한을 바꿀 수 없다. 권한 재정의는 모듈 생성 시 host 코드가 소유한다(미등록 도구 키·잘못된 값은 생성 시 throw).

## 3. Transport · 호환 매트릭스

| 항목 | 상태 | 근거 |
| --- | --- | --- |
| 로컬 `stdio` | **TESTED PASS** | 공식 `@modelcontextprotocol/sdk@1.32.2` `StdioClientTransport` + frozen MCPilot0001 Runtime/stdio transport, E2E 50/50 |
| Streamable HTTP | **TESTED PASS (loopback + Bearer)** | frozen MCPilot0001 `startHttpServer` `/mcp`, 무인증 401·두 세션 `SESSION_MISMATCH` 확인 |
| 공개 무인증 HTTP | **DENIED (지원 안 함)** | Bearer 토큰 없으면 기동 거부, 비루프백은 토큰 필수(플랫폼 강제) |
| 자체 MCP 서버 프레임워크 | 없음 | frozen MCPilot0001 Runtime·Transport 그대로 사용 |
| MCPilot0001 Module SDK | 호환 (구조 동일) | `McpModule`·`ToolDefinition`·`ToolResult`·`ExecutionContext` 구조; 실제 Runtime 등록으로 검증 |
| Schema validator | Ajv 2020-12 strict (MCPilot0001 SchemaStore) | 124/124 등록 통과, 호출 출력은 `outputValidator`로 실제 검증 |
| `MCPilot0001` core 수정 | **없음** | read-only 참조만 |

## 4. 연결 대상(client) 상태

| client | 상태 | 비고 |
| --- | --- | --- |
| 공식 MCP SDK client 1.32.2 (표준 transport) | **TESTED PASS** | stdio + Streamable HTTP 모두 실호출 |
| HDAI / HD2AI | **NOT RUN (B/소비자 레포 PO 승인 필요)** | 기존 MCP client 등록·발견·실행 인터페이스는 `CLIENT_CONNECTION_GUIDE.md` 참조 |
| CHAI / CH2AI | **NOT RUN (B/소비자 레포 PO 승인 필요)** | 동일 |
| 실모델(LLM) E2E | **NOT RUN** | 모델 없는 표준 전송 증거만 확보 |

## 5. 미검증 · 차단

- 소비자 레포(HDAI/HD2AI/CHAI/CH2AI) 변경·실연결은 각 레포 PO 별도 승인 범위라 이번 A에서는 수행하지 않았다(`NOT RUN`).
- `MCPilot0001`은 비공개 동결 저장소로, 공개 CI에는 존재하지 않는다 → `vitest` compat 테스트는 `MCPILOT_DIR` 미설정 시 skip이며, 증빙은 E2E 실행 결과 JSON에 남긴다.
- Workbench/Desktop GUI 통합(모듈 on/off UI, 파일 등록 UI)은 Pickle B 범위다.
