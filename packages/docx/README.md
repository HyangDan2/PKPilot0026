# `@pkpilot0026/docx` — placeholder

**소유: Pickle A**

WO-0000B 기준선에서는 디렉터리·워크스페이스만 잡아 둔다. 실제 구현은 이후 Gate에서 이 패키지에 들어간다.

## 제약 (전 패키지 공통)

- 순수 TypeScript: `lib`에 `DOM` 없음, `types` 비어 있음 → Browser · Node · Tauri WebView 공용.
- Node.js 비의존: `node:*`·`fs`·`path` import 금지(`tests/core/purity.test.ts` 검사).
- 입출력 경계는 `Uint8Array`(파일 경로·DOM 비의존).
