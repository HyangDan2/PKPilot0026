# `@pkpilot0026/docx` — DOCX 엔진

**소유: Pickle A · WO-0000A**

```ts
import { DocxDocument } from '@pkpilot0026/docx';

const doc = DocxDocument.open(bytes);
doc.setText({ kind: 'paragraph', paragraphIndex: 2, runIndex: 1, text: '수정' });
doc.setText({ kind: 'tableCell', table: 0, row: 4, col: 0, runIndex: 0, text: '셀' });
doc.setText({ kind: 'paragraph', partName: 'word/header1.xml', paragraphIndex: 0, runIndex: 0, text: '머리글' });
const out = await doc.export();
```

| 표면 | 설명 |
| --- | --- |
| `DocxDocument` | 계약 `DocumentSession` 구현. 본문 파트는 루트 관계(`…/officeDocument`)로 해석 |
| `bodyPartName`, `headerFooterParts()` | 관계 그래프 기준 파트 해석 |
| `docxEngine` | 계약 `OfficeEngine` 바인딩(`open`만) |
| `DOCX_CAPABILITY` / `DOCX_UNSUPPORTED` | 지원·보존·미지원 기능 목록 |
| `@pkpilot0026/docx/create` | `createDocx(spec)` — `docx@9.16.2`, **신규 생성 전용** |

## 지켜지는 것

- `w:t` 런 내부만 바꾼다 → 스타일·번호매기기·이미지·각주·customXml·머리글 파트가 바이트 동일하게 남는다.
- 표 셀 편집은 형제 셀·표 구조를 건드리지 않는다.
- 변경 없으면 `export()`는 원본 바이트를 그대로 돌려준다.

## 아직 없는 것

스타일·이미지 교체·표 구조 변경·섹션/페이지 레이아웃·주석 편집은 `UNSUPPORTED_FEATURE`다(WO-0002A/0003A).

## 제약

- 순수 TypeScript: `lib`에 `DOM` 없음 → Browser · Node · Tauri WebView 공용.
- 생성 엔트리에서만 `docx`를 import한다.
