# `adapters/mcp` — `@pkpilot0026/mcp-adapter`

**소유: Pickle A** · WO-0005A A502

문서 함수를 **Agent/MCP 도구**로 노출하는 어댑터다. **MCP 서버 구현은 아니다** — 서버
프레임워크는 R2.0(`MCPilot0001` Module SDK) 범위다. 여기서는 그 서버가 쓸 도구 기술자와
실행 경로만 고정한다.

## 도구 목록 (`tools/list` 모양)

```ts
import { PPTX_MANIFEST } from '@pkpilot0026/pptx';
import { DOCX_MANIFEST } from '@pkpilot0026/docx';
import { createAgentTools, toolListJson } from '@pkpilot0026/mcp-adapter';

const { tools, count, digest } = toolListJson([PPTX_MANIFEST, DOCX_MANIFEST]);
// count = 74 (PPTX 40 + DOCX 34), digest = 목록 전체 sha256
```

도구 하나는 `{ name(함수 id), description, title{ko,en}, inputSchema, outputSchema,
errorCodes, annotations{destructive, idempotent, creates, preservation} }`다.
`inputSchema`는 manifest의 입력 JSON Schema **그 객체**이므로 도구 설명과 엔진 검증이
갈라지지 않는다.

쓰기/조회 분류는 함수 동사로 한다: `inspect·list·find·capability·status·state·check`가
읽기, 나머지는 쓰기(`destructive:true`). 모르는 동사는 안전한 쪽(쓰기)으로 분류한다.

## 호출

```ts
import { invokeAgentTool } from '@pkpilot0026/mcp-adapter';

const result = await invokeAgentTool(session, 'pptx.text.replace',
  { find: 'OLD', replace: 'NEW' }, { includeDocument: true });

// { ok, tool, value, error, changedParts, revisionBefore/After,
//   document: { bytesBase64, byteLength, sha256 } | null }
```

- 도구 이름 = 함수 id → 매핑 표가 없다.
- 실행은 `@pkpilot0026/core`의 `invokeFunction`을 그대로 통과한다(CLI·Workbench·Node 어댑터와 같은 경로).
- 미정의 함수는 엔진과 같은 규칙으로 `UNSUPPORTED_FEATURE`.
- `errorContractTable()`은 모델이 재시도 판단에 쓰는 오류 표다.

## R2.0 연결 지점

1. MCP 서버에서 `toolListJson(manifests).tools`를 `tools/list`로 그대로 반환.
2. `tools/call`에서 `invokeAgentTool(session, tool, arguments)` 호출.
3. 세션은 문서 열기(브라우저 어댑터 또는 Node 어댑터)에서 얻는다 — 어댑터별 새 실행 경로 금지.
4. 바이트는 base64 전송 형태로만 나간다(`includeDocument`).
