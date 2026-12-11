# `@pkpilot0026/pptx` — PPTX 엔진

**소유: Pickle A · WO-0000A**

```ts
import { PptxDocument } from '@pkpilot0026/pptx';

const doc = PptxDocument.open(bytes);              // 구조 검증 포함
const slide = doc.slides()[0];                     // p:sldIdLst + 관계 기준
const run = doc.findRuns('Hello')[0];
const result = doc.setText({
  slideIndex: run.slideIndex,
  shapeId: run.shapeId,
  paragraphIndex: run.paragraphIndex,
  runIndex: run.runIndex,
  text: '안녕',
  expectedText: 'Hello',                           // 낙관적 잠금(선택)
});
const out = await doc.export();                     // 변경 없으면 원본 바이트 그대로
```

| 표면 | 설명 |
| --- | --- |
| `PptxDocument` | 계약 `DocumentSession` 구현. `open`·`slides`·`runs`·`findRuns`·`setText`·`setTexts`·`inspect`·`execute`·`export`·`validate` |
| `pptxEngine` | 계약 `OfficeEngine` 바인딩(`open`만; `create`는 별도 엔트리) |
| `PPTX_CAPABILITY` / `PPTX_UNSUPPORTED` | 지원·보존·미지원 기능 목록 |
| `PPTX_FUNCTIONS` | 함수 카탈로그(`pptx.text.set`, `pptx.text.setBatch`, `pptx.presentation.create`) |
| `@pkpilot0026/pptx/create` | `createPptx(spec)` — `pptxgenjs@4.0.1`, **신규 생성 전용** |

## 지켜지는 것

- 텍스트 런 치환은 대상 런 내부 구간만 바꾼다(파트 전체 재작성 없음).
- `meta.changedParts`는 **그 호출이** 바꾼 파트다. 같은 값 재설정은 `[]`.
- 실패는 무변경(스냅샷 롤백)이고, 실패 응답에 문서 바이트를 싣지 않는다.
- 차트·임베디드 워크북·노트·customXml·테마·매크로는 **보존**하고 `meta.unsupported`에 보고한다.

## 아직 없는 것

슬라이드 추가·삭제·복제, 도형 위치/크기, 스타일·이미지·차트 데이터 편집은 `UNSUPPORTED_FEATURE`다(WO-0002A/0003A).

## 제약

- 순수 TypeScript: `lib`에 `DOM` 없음, `types` 비어 있음 → Browser · Node · Tauri WebView 공용.
- Node.js 비의존(`tests/core/purity.test.ts` 검사). 생성 엔트리에서만 `pptxgenjs`를 import한다.
