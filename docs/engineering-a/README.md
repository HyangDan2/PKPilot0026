# docs/engineering-a — Pickle A 엔지니어링 문서

**소유: Pickle A**

Gate A0(계약·OPC·PPTX/DOCX 리더·CLI) 설계·검증 문서가 들어올 자리다.
WO-0000B에서는 디렉터리만 만들었고, 인수 조건은
[`HANDOFF_TO_A.md`](../engineering-b/wo-0000/HANDOFF_TO_A.md)에 정리되어 있다.

## A가 이어받는 것

1. `packages/contracts` — `DocumentFormat`/`FormatDescriptor` 자리를 실제 계약으로 교체
2. `packages/core` — 공용 파이프라인(스트림·오류·진행률) 구현
3. `packages/opc` — `[Content_Types].xml`·`_rels`·ZIP 엔트리 순회
4. `packages/pptx`·`packages/docx` — 리더/라이터
5. `apps/cli`·`adapters/mcp` — 진입점 구현
6. `fixtures/pptx`·`fixtures/docx` — 픽스처 추가
