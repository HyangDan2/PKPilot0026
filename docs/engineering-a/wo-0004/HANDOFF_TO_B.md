# WO-0004A — HANDOFF TO B

**PKPilot0026 — Office Standalone** · Pickle A → Pickle B
작성 2026-12-12 · 기준 `origin/beta` `a725e80` · 브랜치 `feat/wo-0004-a`

이 문서는 WO-0004A에서 **B가 알아야 할 계약 변경·공유 자산·주의사항**만 모은다.
B 소유 영역(`packages/xlsx`, `apps/workbench`, `apps/desktop`, `docs/engineering-b/`)은
수정하지 않았다.

## 1. 계약 변경 — 암호화 OOXML은 열기 단계에서 거부

| 이전 (WO-0000A~0003A) | 이후 (WO-0004A) |
| --- | --- |
| `PptxDocument.open`/`DocxDocument.open`이 세션을 돌려주고 `inspect().unsupported`에 `encrypted.package`(`action: 'blocked'`)를 보고 | 두 엔진 모두 **`PackageError('UNSUPPORTED_FEATURE')`를 던진다** |

- 이유: 보존 편집이 불가능한 입력에 세션을 주면 호출자가 "열림 = 처리 가능"으로 오해한다
  (Gate A4 False Success 0). 오류 코드는 계약의 `UNSUPPORTED_FEATURE` 그대로다.
- 워크벤치 영향: `apps/workbench/src/App.tsx`의 `openFile`이 이미 열기 예외를 잡아
  `setNotice({kind:'error'})`로 표시하므로 **코드 수정 불필요**. 오류 문구는
  "암호화된 OOXML 패키지는 열지 않는다"다.
- XLSX: B 엔진은 자체 열기 경로를 쓰므로 영향 없음. 같은 정책을 원하면
  `EncryptedPackage`/`EncryptionInfo` 파트 존재 시 열기를 거부하면 된다.

## 2. 검증 통계 확장 — `DocumentValidation.stats.signatureParts`

`@pkpilot0026/contracts`의 `DocumentValidation.stats`에 **선택 필드**가 추가됐다.

```ts
signatureParts?: string[]; // `_xmlsignatures/` 아래 파트. 없으면 빈 배열/미정의
```

- `OoxmlPackage.validatePackage()`가 항상 채운다. 기존 소비자는 무시해도 된다.
- 매크로(`macroParts`)·암호화(`encrypted`)와 같은 "식별만, 실행·검증 없음" 정책이다.
- 워크벤치 검사기에서 "전자서명 있음(편집 시 무효)" 배지를 원하면 이 필드를 쓰면 된다.

## 3. 새 공용 방어선 (B도 같은 `opc`를 쓴다)

| 변경 | 호출자 영향 |
| --- | --- |
| `unzipParts(bytes, limits?)`, `unzipMap(bytes, limits?)` | 기존 호출 그대로 동작(기본 `DEFAULT_EXECUTION_LIMITS`). XLSX가 자체 한도를 넘기려면 두 번째 인자 사용 |
| `readZipDirectory(bytes)` | 새 함수. ZIP을 전개하지 않고 엔트리 이름·압축/전개 크기 반환 |
| `inspectZipEntries(bytes, limits?)` | 새 함수. 전개 전 한도·경로·중복 이름 검사, 위반 시 `PackageError` |
| `scanXmlResources(xml, limits?)` | 새 함수. DOCTYPE/ENTITY·깊이·요소 수·크기 위반 목록 반환 |
| `validatePackage` | XML 파트에서 `scanXmlResources` 위반을 `UNSAFE_XML ...` 오류로 승격 → `INVALID_PACKAGE` |

주의:
- **ZIP64는 이제 명시적으로 `INVALID_PACKAGE`**다(이전에는 fflate가 처리하거나 실패).
  XLSX 픽스처 중 ZIP64로 저장된 것이 있으면 알려 달라.
- 중복 엔트리 이름도 `INVALID_PACKAGE`다(이전에는 마지막 엔트리가 이겼다).
- XML에 `<!DOCTYPE>`/`<!ENTITY>`가 있으면 열기가 실패한다. OOXML 표준 문서에는 없다.

## 4. 보존 계측 하네스 — B가 재사용할 수 있는 것

`tests/support/preservation.ts`는 포맷별로 나뉘어 있지만 패턴은 공용이다.

- `measurePptx`, `measureDocx`: No-op 바이트 동일, 파트 해시 diff(대상/비대상), 재열기 구조
  검증, 그룹별(media/chart/embedding/theme/style/font) 보존, 결정론적 재내보내기.
- XLSX용 `measureXlsx`를 추가하려면 같은 `PartDiffSummary`/`StructureCheck` 타입을 재사용하면
  증빙 JSON 형식이 같아진다. **B 영역 파일은 만들지 않았다** — 필요하면 B가 자기 테스트
  디렉터리에서 이 모듈을 import 하거나 복제해 쓰면 된다.

## 5. 테스트에서 주의할 점

- 편집 가능한 문단/런을 고를 때 **각주·미주·주석 참조, 필드(`fldChar`/`fldSimple`/
  `instrText`), 그림·하이퍼링크·북마크가 있는 문단은 `docx.paragraph.setText`가
  `UNSUPPORTED_FEATURE`로 거부**한다(WO-0004A A406 수정). 회귀 테스트에서 "첫 문단"을
  무조건 편집하면 실패할 수 있다 — 계측 하네스처럼 편집 가능한 후보를 찾아라.
- 같은 이유로 `07-footnotes.docx`의 첫 두 문단은 편집 거부가 정상이다.
- 실패한 편집/abort 뒤 `export()`는 원본 바이트와 같아야 한다(계약 불변식). 새 테스트에서도
  이 불변식을 깨지 말 것.

## 6. 공유 픽스처

| 경로 | 내용 |
| --- | --- |
| `fixtures/pptx/golden/` | PPTX 16종 — 표·차트 4종·이미지·노트·도형·레이아웃 11종·하이퍼링크·48장 덱·복합·매크로 |
| `fixtures/docx/golden/` | DOCX 15종 — 스타일·표·이미지·머리글/바닥글·다단·각주·TOC·번호·유니코드·북마크·사용자 스타일·150문단·중첩 표·복합 |
| `fixtures/corrupt/` | 비정상 9종 — 손상·경로 탈출·XXE·ZIP Bomb·암호화 스텁 |
| `fixtures/GOLDEN_INVENTORY.md` | 전체 목록·파트 수·검증 목적 |
| `docs/engineering-a/wo-0004/evidence/*.json` | 보존 계측·SDK 검증 증빙 |

전 픽스처는 `ooxml-validate@0.0.5` valid다(부정 통제 제외). XLSX 픽스처는 이번 범위가 아니다.

## 7. CI (권한 필요 — 아직 워크플로에 넣지 않음)

이 저장소의 GitHub App은 `workflows` 권한이 없어 **워크플로 파일 변경을 푸시할 수 없다**
(`refusing to allow a GitHub App to create or update workflow ... without workflows permission`).
그래서 `fixtures-a` 잡은 PR에 포함하지 않았고, 아래 블록을 그대로 붙이면 된다.

`.github/workflows/ooxml-nightly.yml`의 `jobs:` 아래에 추가:

```yaml
  fixtures-a:
    name: WO-0004A fixtures — preservation · full schema sweep
    runs-on: ubuntu-latest
    timeout-minutes: 25
    steps:
      - name: Checkout
        uses: actions/checkout@v4

      - name: Setup Node.js 24
        uses: actions/setup-node@v4
        with:
          node-version: 24
          cache: npm

      - name: Install
        run: npm ci

      # A 소유 픽스처 35종의 No-op 바이트 보존·비대상 파트 변경 0·관계 정합성 계측
      - name: Preservation metrics
        run: npm run qa:preservation

      # 픽스처 35 + 편집 산출물 35 + 부정 통제 1 = 71파일 Open XML SDK 검증
      - name: Full schema sweep (fixtures + edited)
        env:
          OOXML_VALIDATE_SKIP_ATTESTATION: '1'
        run: npm run qa:ooxml:a
```

- 두 스크립트는 로컬에서 그대로 실행 가능하다(`npm run qa:preservation`, `npm run qa:ooxml:a`).
- 기존 `oracle` 잡(B의 `qa:ooxml`)은 그대로다. 두 잡은 독립이며 서로의 산출물을 쓰지 않는다.
- 워크플로 권한을 가진 계정/토큰으로 위 블록을 추가하면 PR·beta 푸시·야간에 자동 검증된다.

## 8. B에게 요청하는 확인

1. XLSX 열기 경로에 ZIP64·중복 엔트리 문서가 섞여 있지 않은지(있다면 공유).
2. 워크벤치에서 암호화 파일 열기 오류 문구가 사용자에게 충분히 설명되는지(현재는 배너).
3. WO-0005A(Runtime Parity)에서 CLI/Node 경로가 같은 `opc` 방어선을 타는지 — A가 준비한다.
