# `@pkpilot0026/contracts` — placeholder

**소유: Pickle A · Gate A0**

WO-0000B는 모노레포 기준선만 세운다. 이 패키지에는 계약의 자리(`FormatDescriptor` 등)만 두었고,
문서 모델·검증기·버전 협상 규칙은 Gate A0 산출물로 교체한다.

## 제약

- DOM 비의존: `tsconfig`의 `lib`에 `DOM`이 없다.
- Node.js 비의존: `fs`·`path` 등 `node:*` import 금지(`tests/core/purity.test.ts`가 검사).
- ESM, `strict`, `verbatimModuleSyntax`.

## 빌드

```bash
npm run typecheck:packages   # tsc -b packages/tsconfig.json → packages/contracts/dist
```
