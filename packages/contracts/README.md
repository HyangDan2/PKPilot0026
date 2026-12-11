# `@pkpilot0026/contracts` — Office Common Function Contract **v0.2.0**

**소유: Pickle A · WO-0000A Gate A0**

12개 계약 영역을 타입으로 고정한다. **타입과 상수만** 있고 실행 코드는 없다
(실행은 `core`·`opc`·`pptx`·`docx`).

| 영역 | 표면 |
| --- | --- |
| Function Identity / Description | `FunctionIdentity`, `FunctionDescription` |
| Input / Output Schema | `JsonSchema`, `InputSchema`, `OutputSchema` |
| Error Contract | `COMMON_ERROR_CODES`(11종), `OperationError`, `ERROR_INVARIANTS` |
| Capability | `Capability`, `FeatureCapability`, `UnsupportedHandling`, `UnsupportedFeatureReport` |
| Document / Object Identity | `DocumentIdentity`, `ObjectIdentity` |
| Document Revision | `DocumentRevision` (`sha256:<12hex>:<byteLength>`) |
| Execution Result | `ExecutionResult`, `ExecutionMeta`, `BatchRequest/Result`, `Transaction` |
| 공용 재사용 경계 | `PartStore`, `XlsxEngineSurface`, `OfficeEngine`, `DocumentSession` |
| 적합성 | `CONFORMANCE_CHECKS` (CC-01~CC-08), `FunctionRegistryEntry` |

## 확정 사항 (v0.2)

- `documentId`는 **호출자 발급·영속**, 엔진은 `contentHash`로 검증만 한다.
- 파트 표기는 **`partName` 단일**.
- 오류 코드 11종 — 신규 `INVALID_REQUEST`(스키마 위반)와 `UNSUPPORTED_VALUE`(표현 불가)를 구분.
- `CancellationSignal`은 DOM `AbortSignal`을 직접 쓰지 않는다(`lib: ES2022`에서 컴파일, 실제 `AbortSignal` 대입 가능).

## 제약

- DOM 비의존(`lib`에 `DOM` 없음), Node.js `fs` 비의존(`tests/core/purity.test.ts` 검사).
- ESM, `strict`, `verbatimModuleSyntax`.

## 빌드

```bash
npm run typecheck:packages   # tsc -b packages/tsconfig.json → packages/contracts/dist
```
