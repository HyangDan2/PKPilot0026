# `@pkpilot0026/core` — 공용 문서 파이프라인 코어

**소유: Pickle A · WO-0000A**

계약(`@pkpilot0026/contracts`)만 알고, OPC도 포맷도 모른다. 모든 엔진이 똑같이 필요로 하는 순수 조각만 둔다.

| 모듈 | 제공 |
| --- | --- |
| `sha256` | 순수 TS SHA-256 (`sha256Hex`, `contentHash`, `revisionId`) — `node:crypto`·`crypto.subtle` 미사용 |
| `revision` | `identityFor`, `deriveDocumentId`, `revisionOf`, `parseRevision`, `verifyDocumentIdentity` |
| `result` | `operationError`, `unsupportedFeature`, `metaFor`, `okResult`, `failResult` |
| `schema-validator` | 계약 `JsonSchema` 부분집합 검증기(ajv 없이) — `validateSchema` |
| `limits` | `checkPackageLimits`, `isSafePartName` (ZIP 경로 탈출·자원 한도) |
| `runtime` | `detectRuntime`, `monotonicMs` (전역을 직접 참조하지 않음) |

```ts
import { identityFor, revisionOf, validateSchema } from '@pkpilot0026/core';

const identity = identityFor('pptx', bytes, { documentId: 'doc:tab-1' });
const revision = revisionOf(bytes);
```

## 제약

- DOM 비의존(`lib`에 `DOM` 없음), Node.js `fs`·`process`·`Buffer` 비의존.
- 입출력은 `Uint8Array`.
