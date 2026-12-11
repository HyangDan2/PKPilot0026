# `@pkpilot0026/opc` — OPC(ZIP·관계) 계층

**소유: Pickle A · WO-0000A**

OPC 패키지를 다루는 유일한 장소다. ZIP 컨테이너·콘텐츠 타입·관계 그래프·파트 매니페스트·구조 검증.

| 모듈 | 제공 |
| --- | --- |
| `zip` | `unzipParts`, `unzipMap`, `zipParts`(결정론), `partText` — fflate 0.8.4 |
| `xml` | `iterTags`, `scanPptxRuns`, `scanDocxRuns`, `replaceRunText`, `applyTextEdits`, `xmlValidation` — fast-xml-parser는 검증/조회 전용 |
| `content-types` | `parseContentTypes`, `contentTypeOf`, `rebuildContentTypesXml` |
| `relationships` | `readRelationships`, `resolveTarget`, `relsPartFor`, `sourcePartForRels` |
| `package` | `OoxmlPackage`, `buildManifest`, `diffManifests`, `validatePackage` |
| `part-store` | `PackagePartStore` — 계약 `PartStore` 구현(+`snapshot`/`restore` 롤백) |
| `errors` | `PackageError` (계약 `ErrorCode`를 그대로 쓴다) |

## 원칙

1. **파트 페이로드는 재직렬화하지 않는다.** XML 라이브러리는 검증·조회에만 쓴다.
2. **결정론적 재패키징.** 고정 mtime·파트명 정렬·고정 압축 레벨 → Node·브라우저가 같은 바이트.
3. **이름은 열기 전에 검증한다.** 절대경로·`..`·역슬래시·드라이브 문자·NUL 거부.
4. **관계 그래프가 정본.** 파일명 규칙으로 파트를 추측하지 않는다
   (예: 3번 슬라이드의 노트가 `notesSlide2.xml`).

```ts
import { OoxmlPackage, PackagePartStore, diffManifests, buildManifest } from '@pkpilot0026/opc';

const pkg = OoxmlPackage.open(bytes);          // 구조 검증은 { validate: true }
const store = new PackagePartStore(pkg);
```
