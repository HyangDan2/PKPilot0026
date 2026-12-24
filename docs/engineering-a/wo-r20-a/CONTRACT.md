# R2.0 Office MCP Module — 계약 (Pickle A 제출)

- 이슈: `HyangDan2/PKPilot0026#86` (`WO-PK0026-R20-0001-REV00` — Office MCP Module / Agent Integration)
- 담당: **Pickle A (Core + MCP Module)**
- 기준: `beta` R1.3 Closure **exact `0dcfe41b7988d103f5c2c659e2641f512c54e936`** · Contract **v1.3.0** (118함수 = PPTX 51 · DOCX 42 · XLSX 25)
- 작업 브랜치: `feat/r20-agent-integration-a`
- 구현 패키지: `packages/office-mcp-module` (`@pkpilot0026/office-mcp-module`) · 모듈 `office@2.0.0`

이 문서는 Pickle B(Integration + Workbench/Desktop)와 PO가 조기 합의에 쓰는 **A 확정 계약**이다.
단일 정본은 코드의 `packages/office-mcp-module/src/registry.ts` · `policy.ts` · `errors.ts`이며,
[`TOOL_INVENTORY.json`](./TOOL_INVENTORY.json)은 그 정본에서 결정론적으로 생성된다.

---

## 1. 도구 정본 (이름 · 스키마 · 버전 · 효과 · 오류)

### 1.1 도구 집합 — 124개

| 구분 | 수 | 원천 |
| --- | --- | --- |
| 엔진 도구 | **118** | `@pkpilot0026/mcp-adapter`의 `createAgentTools([PPTX_MANIFEST, DOCX_MANIFEST, XLSX_MANIFEST])` 기술자 재사용 |
| 생명주기 도구 | **6** | 모듈 소유: `office_document_open` · `office_document_create` · `office_document_validate` · `office_document_save` · `office_document_close` · `office_document_list` |

- 도구 목록 다이제스트: `officeToolListJson().digest = 3e1a1373ac237578fe9afdb515e6fe841f132dab6703ec83ff613d2397ed108a`
- 도구 추가·스키마 수정은 `registry.ts` 한 곳에서만 한다. 손으로 쓴 도구 표·중복 도구·별칭 없음.

### 1.2 도구 이름 — 기계적 단일 투영

- frozen `MCPilot0001`의 `@mcpilot/contracts` `TOOL_NAME_PATTERN = ^[a-zA-Z0-9_-]{1,64}$`는 점(`.`)을 거부한다
  (문서 예시에도 `calc.add` 거부가 명시). `MCPilot0001` core는 동결이라 바꾸지 않는다.
- 그래서 도구 이름은 **한 가지 규칙**만 적용한다: `toolName = functionId.replaceAll('.', '_')`
  (예: `pptx.text.set` → `pptx_text_set`, `docx.table.deleteColumn` → `docx_table_deleteColumn`).
  118함수 모두 길이 ≤ 29, 1:1 유일 투영이며 역매핑(`functionId`)을 레지스트리에 함께 둔다. 특수 케이스·별칭·접미사 없음.
- 원본 `functionId`는 도구 설명(description), 도구 manifest `functionId`, 결과 `meta.functionId`에 그대로 남는다.
- 생명주기 도구는 `office_*` 접두로 고정.

> PO/B 확인 포인트: 점이 있는 원본 id를 그대로 노출하려면 `MCPilot0001` core(`TOOL_NAME_PATTERN`) 변경이 필요하며 이는 A 경계 밖이다.

### 1.3 입력 스키마 (봉투)

- **엔진 문서 도구 116개** (`requiresDocument: true`):

```json
{
  "type": "object",
  "additionalProperties": false,
  "required": ["documentId", "input"],
  "properties": {
    "documentId": { "type": "string", "minLength": 1, "maxLength": 200 },
    "input": { "...manifest 입력 스키마 그 객체 그대로..." },
    "expectedRevision": { "type": "string", "minLength": 1, "maxLength": 200 },
    "includeDocument": { "type": "boolean", "default": false }
  }
}
```

- `input` 서브스키마는 manifest `entry.input.schema`와 **깊은 동등**(같은 객체)이다. 엔진 검증·manifest·도구 기술자 3자가
  갈라지지 않는다. `expectedRevision`은 엔진 실행 옵션(`invokeFunction`의 `expectedRevision`)으로, `includeDocument`는
  `invokeAgentTool` 옵션으로 전달된다.
- **새 문서 바이트 create 2종**(`pptx_presentation_create`·`docx_document_create`, `requiresDocument: false`)은 봉투 없이
  manifest 입력 스키마를 그대로 쓴다(세션 문서와 무관, 바이트를 반환).
- **생명주기 도구 6개**는 [§4](#4-생명주기-도구-6개-계약)의 스키마를 쓴다.
- 모든 도구의 `outputSchema`는 manifest 출력 스키마(또는 생명주기 자체 스키마)와 같고, 성공 `structuredContent`는
  MCPilot0001 Harness의 Ajv 2020-12 strict `outputValidator`를 실제로 통과한다.

### 1.4 결과 타입 (`structuredContent`)

엔진 실행 도구(execution-result, 116개) 성공 시:

```json
{
  "ok": true,
  "value": { "...manifest value 스키마 그대로..." },
  "meta": {
    "functionId": "pptx.text.replace",
    "functionVersion": "1.0.0",
    "documentType": "pptx",
    "revisionBefore": "sha256:<12hex>:<bytes>",
    "revisionAfter": "sha256:<12hex>:<bytes>",
    "changedParts": ["ppt/slides/slide2.xml"]
  },
  "tool": "pptx_text_replace",
  "documentId": "ptx-1",
  "document": {
    "documentId": "ptx-1",
    "revision": "sha256:…",
    "sha256": "<64hex>",
    "byteLength": 14943,
    "bytesBase64": "… (includeDocument=true일 때만)"
  }
}
```

- `ok`·`value`·`error`·`meta`는 manifest `ExecutionResult` 봉투와 일치한다(`value`는 성공 시에만, 실패는 `isError`).
- 추가 필드 `tool`·`documentId`·`document`는 manifest 출력 스키마가 `additionalProperties`를 제한하지 않아 허용된다.
- 새 문서 바이트 도구는 `{ format, bytes(base64), byteLength, sha256 }` = manifest `CreatedDocumentBytes` 그대로다.
- `includeDocument` 기본값은 `false` — 문서 바이트(base64)는 호출자가 요청할 때만 싣는다(불필요한 대용량 전송 금지).
  바이트를 싣는 경우 `content` 텍스트에는 요약만 두고 실제 bytes는 `structuredContent.document.bytesBase64`에만 둔다.
- 조회 도구의 `value` 등은 엔진 반환을 가공하지 않는다.

### 1.5 오류 계약

모든 실패는 `isError: true` + `content[0].text`의 JSON:

```json
{ "status": "error", "code": "PERMISSION_DENIED", "message": "…", "recoverable": false, "documentUnchanged": true, "details": { "…": "…" } }
```

- **성공 위장 없음**: `ok:false`·거부·취소·실패는 절대 `isError` 없이 성공으로 나가지 않는다. 성공 결과의 `ok`는 항상 `true`.
- 단일 오류 표: `OFFICE_ERROR_DEFINITIONS` (`errors.ts`). 세 출처:
  1. `engine` — 계약 `COMMON_ERROR_CODES` 11종 그대로(`INVALID_PACKAGE`, `INVALID_REQUEST`, `PART_NOT_FOUND`, `TARGET_NOT_FOUND`,
     `AMBIGUOUS_TARGET`, `UNSUPPORTED_VALUE`, `UNSUPPORTED_FEATURE`, `BATCH_CONFLICT`, `STALE_REVISION`, `LIMIT_EXCEEDED`, `INTERNAL`).
  2. `office-mcp-module` 14종 — `PERMISSION_DENIED`, `APPROVAL_REQUIRED`, `WORKSPACE_NOT_FOUND`, `PATH_OUTSIDE_WORKSPACE`,
     `FILE_NOT_FOUND`, `FILE_EXISTS`, `UNSUPPORTED_FORMAT`, `DOCUMENT_NOT_FOUND`, `DOCUMENT_EXISTS`, `SESSION_MISMATCH`,
     `REVISION_REQUIRED`, `EXTERNAL_MODIFICATION`, `SAVE_FAILED`, `TOOL_CANCELLED`.
  3. `mcpilot0001` 플랫폼 코드 — `TOOL_NOT_FOUND`(JSON-RPC `-32602`로 나감), `INVALID_ARGUMENTS`(Harness Ajv 입력 검증 실패),
     `TOOL_HANDLER_ERROR`, `TOOL_TIMEOUT`, `TOOL_CANCELLED`, `TOOL_NOT_ALLOWED`, `OUTPUT_SCHEMA_MISMATCH`, `PAYLOAD_TOO_LARGE`,
     `SESSION_EXPIRED`, `UNAUTHORIZED`.
- 엔진 오류는 `details.engineDetails`·`partName`·`object`에 원인을 보존하고 `documentUnchanged: true`다.

### 1.6 버전

| 항목 | 값 | 설명 |
| --- | --- | --- |
| 모듈 버전 | `office@2.0.0` | semver, `OFFICE_MCP_MODULE_VERSION` |
| 도구 manifest 버전 | `1.0.0` | `OFFICE_MCP_TOOL_MANIFEST_VERSION` — 레지스트리 묶음 버전 |
| 함수 버전 | `1.0.0` | manifest `entry.version` → `meta.functionVersion` |
| 계약 버전 | `1.3.0` | `CONTRACT_VERSION` — 엔진 계약은 변경하지 않음 |

---

## 2. 권한 정책 (host 승인 연동)

| 효과 | 기본 권한 | 조건 | 도구 수 |
| --- | --- | --- | --- |
| `read` | `allow` | 승인 없이 실행 | 29 (엔진 26 + `office_document_open`·`office_document_list`) |
| `validate` | `allow` | 승인 없이 실행 | 1 (`office_document_validate`) |
| `session` | `allow` | 승인 없이 실행 | 1 (`office_document_close`) |
| `mutation` | `ask` | host 승인 훅 `true` + `expectedRevision` 필수 | 79 (엔진 78 + `office_document_save`) |
| `create` | `ask` | host 승인 훅 `true` | 3 (`pptx_presentation_create`·`docx_document_create`·`office_document_create`) |
| `delete` | `deny` | host가 `permissions`로 명시 재정의할 때만 | 11 |
| `external-send` · 미등록 | `deny` | 노출 없음 | 0 |

- **효과 분류 규칙(단일 표, `policy.ts`)**: `entry.creates === true` → `create`; 마지막 동사가
  `delete|deleteRow|deleteColumn|remove|clear` → `delete`; `inspect|inventory|list|read|find|check|refresh|state|status` → `read`;
  그 외 → `mutation`.
  `pptx.ref.refresh`·`pptx.capability.inventory`·`xlsx.sheet.read`처럼 기존 `adapters/mcp` 동사 목록이 쓰기로 잘못 보던 조회 함수도
  이 표에서는 `read`→`allow`다.
- **host 승인 훅**: `createOfficeMcpModule({ approval })`. `ask` 도구는 실행 전에 `OfficeApprovalRequest`
  `{ tool, functionId, effect, permission, documentId, workspaceId?, path?, input }`로 묻고 `true`만 승인이다.
  훅이 없거나 `false`·예외면 `APPROVAL_REQUIRED`(실행 전 거부, 문서·파일 무변경).
- **권한 재정의는 host 소유**: `permissions: { [toolName]: 'allow'|'ask'|'deny' }`를 모듈 생성 시 코드로만 넘긴다.
  미등록 도구 키·잘못된 값은 생성 시 throw(fail-closed). MCP 인자·도구 호출로 권한을 바꿀 수 없다.
- **배치·트랜잭션 우회 차단**: `*.batch.execute`의 `operations[].functionId`와 `*.transaction.apply`의 `functionId`를
  재귀적으로 같은 정책 표로 검사한다. 하위 명령이 `delete`/미등록이면 상위 도구 전체가 `PERMISSION_DENIED`다.
- 승인 대기 중 취소 신호(AbortSignal)가 오면 실행 전에 `TOOL_CANCELLED`로 중단한다.

---

## 3. 파일 · 세션 · 리비전 · 원본 digest 계약

### 3.1 workspace (명시적 허용)

- host가 모듈 생성 시 `workspaces: [{ id, root }]`로 등록한 루트만 허용한다. id 패턴 `^[a-z0-9][a-z0-9_-]{0,31}$`, `root`는 절대 경로.
- 도구 인자는 `{ workspaceId, path }`(상대 경로)만 받는다. 다음은 전부 `PATH_OUTSIDE_WORKSPACE`:
  절대 경로, `/` 시작, `..`·`.` 세그먼트, 빈 세그먼트(`a//b`), 백슬래시, NUL, 드라이브 문자,
  경로 구성요소 중 어느 하나라도 심볼릭 링크, 루트 밖으로 벗어나는 경로.
- `realpath(root)`로 정규화한 루트에 대고 `relative()` 접두를 다시 검증한다. 없는 중간 디렉터리는 `create`에서만 만들 수 있다.
- 등록되지 않은 workspace id·사용할 수 없는 루트는 `WORKSPACE_NOT_FOUND`.
- 파일 참조 문자열은 `fileRef = office://<workspaceId>/<relativePath>` (열기·생성 결과에 포함).

### 3.2 세션 바인딩

- 문서는 **열거나 만든 MCP 세션에만** 바인딩된다(`ctx.session` WeakMap 키). 세션 A에서 연 `documentId`를
  세션 B가 조회·편집·저장·닫기 시도하면 `SESSION_MISMATCH`(다른 세션 소유), 모르는 id는 `DOCUMENT_NOT_FOUND`,
  같은 세션에 같은 id 재등록은 `DOCUMENT_EXISTS`.
- `documentId`는 호출자가 지정하거나 모듈이 `doc_<uuid>`를 발급한다. 전역 소유 맵으로 타 세션 충돌을 `SESSION_MISMATCH`로 막는다.
- stdio는 프로세스 1개 = 클라이언트 세션 1개, HTTP는 Streamable HTTP 세션마다 별도 `SessionScopedState`.

### 3.3 리비전(낙관적 잠금)

- revision 형식은 엔진 계약과 같다: `sha256:<12hex>:<byteLength>`.
- **mutation·create·delete 도구와 `office_document_save`**는 `expectedRevision`이 **필수**다. 없으면 `REVISION_REQUIRED`.
  값이 현재 `session.revision.revision`과 다르면 실행 전 `STALE_REVISION`(문서·파일 무변경). 엔진에도 같은 값이 전달된다.
- 조회·검증 도구는 `expectedRevision`이 없어도 되고, 준 값이 다르면 `STALE_REVISION`이다.
- 성공한 mutation은 `meta.revisionBefore`/`meta.revisionAfter`를 돌려주고, 호출자는 다음 호출의 `expectedRevision`으로 새 값을 써야 한다.

### 3.4 원본 digest · 저장

- 열기/생성 시 원본 바이트 `sha256(hex)`를 `originalDigest`로, 디스크에 마지막으로 알려진 바이트를 `savedDigest`로 기록한다.
- `office_document_save`:
  1. `expectedRevision === 현재 revision` 확인(아니면 `STALE_REVISION`).
  2. **디스크 파일 다시 읽어 `sha256 === savedDigest`** 확인. 외부에서 파일이 바뀌었으면 `EXTERNAL_MODIFICATION`
     (`details.expectedDigest/actualDigest`, 디스크 파일 덮어쓰지 않음).
  3. `session.export()` → 같은 디렉터리에 임시 파일(`.name.<uuid>.tmp`, `wx`) → `fsync` → `rename`(원자적). 실패 시 임시 파일 정리 +
     `SAVE_FAILED`(기존 파일 바이트 보존).
  4. 바이트가 그대로면 `noOp:true`(No-op 보존). 저장 후 `savedDigest`·`savedRevision` 갱신.
- 재개방(`office_document_close` → `office_document_open` or 새 세션) 시 디스크 `originalDigest`가 저장 `sha256`과 같고 내용이 유지된다.

#### 3.4.1 동시성 직렬화 (REV01 P1-2 · P1-3 교정)

검사(`savedDigest`/revision)와 commit(atomic rename)을 분리하지 않고 **대상 경로별 임계 구역**으로 묶는다.

- **락 키**: 정규화된 실제 대상 경로(canonical path). 존재하는 파일은 `realpath`, 새 파일은 `realpath(부모)` + 파일명,
  macOS/Windows(대소문자 비구분)는 소문자 정규화.
- **락 구현**(`packages/office-mcp-module/src/path-lock.ts`): 프로세스 내 FIFO 뮤텍스(프로세스 전역 키) +
  프로세스 간 advisory lockfile(`O_CREAT|O_EXCL`, OS 임시 디렉터리 `pkpilot0026-office-mcp-locks/`).
  소유 pid 사망·장기 경과(기본 120s) stale 락은 원자적 rename 격리 후 내용 대조로 회수한다.
  대기 상한(기본 30s) 초과 시 `SAVE_FAILED`(`details.reason: 'lock-timeout'`, 문서·파일 무변경).
- **P1-2 `office_document_create`**: 락 안에서 대상 경로를 다시 해석(`workspaces.resolve`)해 선점·symlink를 재검사한 뒤,
  임시 파일 쓰기 + `fsync` → `link(temp, target)`(대상이 있으면 커널이 `EEXIST`로 거절) 또는 하드링크 미지원
  파일시스템에서 `open(target, 'wx')`(O_CREAT|O_EXCL) 직접 쓰기. 정확히 1개 호출만 성공하고 나머지는
  **`FILE_EXISTS`**(`isError:true`, `recoverable:true`, `documentUnchanged:true`)로 거절하며 선행 파일을 보존한다. 패자 세션에는 문서가 등록되지 않는다.
- **P1-3 `office_document_save`**: 락 안에서 세션 바인딩·`expectedRevision` 재확인 → 실제 경로 재검사 → 디스크 `sha256` vs `savedDigest`
  → `export()` → 임시 파일 쓰기·`fsync` → `rename` → `savedDigest`/`savedRevision` 갱신을 한 임계 구역으로 수행한다.
  같은 파일을 연 두 세션이 각각 편집해 동시에 저장하면 먼저 잡은 쪽만 성공하고, 후행은 디스크 `sha256`이 자신의 `savedDigest`와
  달라져 **`EXTERNAL_MODIFICATION`**(`details.documentId/expectedDigest/actualDigest`, `recoverable:false`, `documentUnchanged:true`)으로
  실패한다. 리비전 불일치는 `STALE_REVISION`. 실패 세션은 `dirty:true`·revision 불변(가짜 성공 없음), 디스크는 먼저 저장된 수정본 그대로다.
  같은 세션의 중복 동시 save(동일 `expectedRevision`)는 같은 바이트로 귀결되어 `noOp:true`로 안전하다.

### 3.5 데이터 최소화

- 전체 문서 inventory·전문을 기본 응답에 싣지 않는다. `office_document_validate`는 검증 요약·revision·파트/객체 수·미지원 feature 목록만 반환.
- 문서 바이트(base64)는 `includeDocument:true`(엔진 도구) 또는 create 도구/`CreatedDocumentBytes`에서만 나간다.
- 파일 크기 상한: 기본 64 MiB(`maxDocumentBytes`, 초과 시 `LIMIT_EXCEEDED`).

---

## 4. 생명주기 도구 6개 계약

| 도구 | 효과/권한 | 입력 | 출력(`structuredContent`) |
| --- | --- | --- | --- |
| `office_document_open` | read / allow | `{ workspaceId, path, documentId? }` | `{ ok:true, document: DocumentInfo, validation }` |
| `office_document_create` | create / ask | `{ workspaceId, path, format:'pptx'\|'docx'\|'xlsx', documentId?, spec? }` | `{ ok:true, document, validation }` |
| `office_document_validate` | validate / allow | `{ documentId }` | `{ ok:true, documentId, revision, validation, parts, objects, unsupported }` |
| `office_document_save` | mutation / ask | `{ documentId, expectedRevision }` | `{ ok:true, saved:{ documentId, fileRef, workspaceId, path, format, revision, sha256, byteLength, previousDigest, noOp } }` |
| `office_document_close` | session / allow | `{ documentId }` | `{ ok:true, documentId, closed:true }` |
| `office_document_list` | read / allow | `{}` | `{ ok:true, workspaces:[{id}], documents:[DocumentSummary] }` |

- `DocumentInfo = { documentId, fileRef, workspaceId, path, format, revision, originalDigest, savedDigest, byteLength, dirty }`.
- `validation = { ok, errors[], warnings[] }`.
- `create spec`: PPTX는 기존 `pptx.presentation.create` 입력 스키마, DOCX는 `docx.document.create` 입력 스키마,
  XLSX는 `XLSX_CREATE_SPEC_SCHEMA`(`{ meta?, sheets:[{ name, rows, merges?, frozen?, tabColor? }] }`). 스펙 위반은 `INVALID_REQUEST` + 파일 미생성.
- 생성 경로는 기존 엔진만 재사용: `createPptx` · `createDocx` · `createWorkbook`+`writeXlsxBrowser`. 별도 Office 엔진 신규 구현 없음.
- 이미 있는 경로에 create는 `FILE_EXISTS`(덮어쓰지 않음).

---

## 5. Transport

- **로컬 stdio 우선**: `docs/engineering-a/wo-r20-a/tools/office-mcp-stdio-server.ts` — frozen `MCPilot0001` `McpilotRuntime` +
  `startStdioTransport`. 공식 SDK `1.32.2` `StdioClientTransport`로 실호출 검증.
- **Streamable HTTP**: 같은 런타임의 `startHttpServer`(`/mcp`, 공식 SDK `StreamableHTTPServerTransport`)를 재사용한다.
  loopback + Bearer 토큰(>= 32자) 필수, 무인증 요청 401, 비루프백은 토큰 없으면 기동 거부. 공개 무인증 서버 경로 없음.
- 자체 MCP 서버 프레임워크·새 Gateway 없음. `MCPilot0001` core는 수정하지 않는다.
- 모듈은 transport 무관한 `McpModule` 구조체라 부착/해제(`registerModule`/`unregisterModule`)가 자유롭다
  (해제 시 `runtime.registry.size` 124 → 0 → 재등록 124 확인).

---

## 6. Pickle B 통합 시 합의/주의 사항

1. **모듈 등록**: `createOfficeMcpModule({ workspaces, approval, permissions? })`를 B/Desktop host가 조립해
   `MCPilot0001` Runtime `modules`에 넣는다. host는 **파일 등록(workspace root)과 승인 정책**을 소유한다.
   브라우저 단독 실행에서는 임의 파일 접근 금지 — Native host/Desktop만 workspace root를 등록한다.
2. **승인 UI 훅**: `approval(request)`가 `true`를 돌려줄 때만 mutation/생성/저장이 실행된다. 요청 객체의
   `tool`·`effect`·`permission`·`documentId`·`workspaceId`·`path`·`input`을 승인 화면에 그대로 쓸 수 있다.
   삭제(11도구)는 기본 `deny`이며 필요 시 `permissions`로 명시 재정의해야 한다.
3. **도구 이름**: UI/Dashboard 표시는 도구 이름(`pptx_text_set`)과 원본 `functionId`(`pptx.text.set`)를 함께 쓰거나,
   `officeToolListJson().tools`의 `functionId`·`title`을 그대로 표시한다.
4. **봉투**: 엔진 도구 호출은 `{ documentId, input, expectedRevision? }` 봉투다. Workbench UI의 편집 커맨드는
   `office_document_open`/`create`로 받은 `documentId`와 현재 `revision`을 넘긴다.
5. **결과**: 성공은 `structuredContent.meta.revisionAfter`/`changedParts`, 실패는 `isError:true` content JSON `code`를 처리한다.
6. **transport**: Workbench(브라우저 단독)는 MCP 서버를 직접 띄우지 못한다. Desktop/Native host가 stdio 서버(또는 loopback+Bearer HTTP)를
   띄우고 UI는 그 상태(등록/해제/오류)를 보여준다.
7. **R1.3 불변**: 이 브랜치는 `packages/office-mcp-module`·`adapters` 미변경·`docs`·테스트·루트 설정(vitest alias, typecheck:mcp, package-lock)만
   건드린다. Workbench/Desktop UI·Pages·`main`/`beta`·워크플로는 변경 없음.
