# `adapters/node` — `@pkpilot0026/node-adapter`

**소유: Pickle A** · WO-0005A A501

Node.js에서 Office Common Engine을 실행하는 **유일한 Node 표면**이다. 엔진은 파일 시스템을
모르고, 이 어댑터가 경로·IO·포맷 판별만 담당한다. 문서 연산 로직은 없다 — 생성은
`@pkpilot0026/pptx/create`·`@pkpilot0026/docx/create`, 편집은 엔진 세션에 위임한다.

## 쓰는 법

```ts
import { openDocumentFile, invokeOnFile, runPlanOnFile, nodeRuntime } from '@pkpilot0026/node-adapter';

// 열기 + 조회
const { session, format } = await openDocumentFile('deck.pptx');
const inventory = session.inspect();

// 함수 하나 실행(성공 시에만 파일 쓰기)
const { result, written } = await invokeOnFile(
  'deck.pptx',
  { functionId: 'pptx.text.replace', request: { find: 'OLD', replace: 'NEW' } },
  { out: 'deck.edited.pptx' },
);

// 여러 호출을 한 번에(중간 실패 시 문서 무변경)
const plan = await runPlanOnFile('report.docx', {
  planId: 'batch-1',
  steps: [{ stepId: 's1', functionId: 'docx.paragraph.insert', request: { text: '추가' } }],
}, { out: 'report.edited.docx' });

// 런타임 계약으로 쓰기
const runtime = nodeRuntime;           // kind:'node', io: nodeIO
const doc = await runtime.open('pptx', bytes);
```

## 표면

| export | 설명 |
| --- | --- |
| `nodeRuntime` | `RuntimeAdapter` 구현(`kind:'node'`, `engines: {pptx,docx}`, `io`) |
| `NODE_CAPABILITIES` | `readPath·writePath: true`, `nativeFileDialog·download: false`, `worker: true` |
| `detectFormat(bytes)` | OPC 메인 파트로 `pptx`/`docx`/`xlsx` 판별 (확장자 무시) |
| `openDocumentFile` / `exportDocumentFile` | 경로 ↔ 바이트 |
| `createDocumentFile` | 생성 엔진 호출 후 저장(스키마 선검증은 생성 엔트리 책임) |
| `invokeOnFile` / `runPlanOnFile` | headless 호출·계획 + 선택적 저장 |
| `describeRuntimeFailure` | 예외 → `RuntimeErrorReport` |

## 오류 매핑 (A506)

| 상황 | 코드 | stage |
| --- | --- | --- |
| `ENOENT`/`ENOTDIR` | `RUNTIME_IO_NOT_FOUND` | io |
| `EACCES`/`EPERM` | `RUNTIME_IO_DENIED` | io |
| `EISDIR`/`EINVAL`/`ENAMETOOLONG` | `RUNTIME_IO_INVALID` | io |
| OPC로 열 수 없음(`INVALID_PACKAGE`) | `RUNTIME_INVALID_CONTAINER` (+`engineCode`) | format |
| 어댑터에 없는 포맷(XLSX 등) | `RUNTIME_UNSUPPORTED_FORMAT` | format |
| 그 외 엔진 오류 | `RUNTIME_INTERNAL` + `engineCode` | engine |

런타임 오류와 엔진 오류를 섞지 않는 것이 계약이다(계약 `RUNTIME_ERROR_CODES`).

## 제약

- XLSX 엔진은 이 어댑터에 없다(Pickle B 소유). `formats()`가 정직하게 `['pptx','docx']`를 준다.
- 경로는 호출자 책임이다. 어댑터는 `documentId`를 발급하지 않고 엔진 기본(콘텐츠 해시)을 쓴다.
