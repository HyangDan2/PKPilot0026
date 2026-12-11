# XLSX Golden Fixture Inventory — WO-0004B (B408)

생성: `python3 scripts/build-xlsx-golden-fixtures.py` · 18종 정상 · 13종 경계/공격

| 픽스처 | 파트 | 압축 바이트 | 전개 바이트 |
| --- | ---: | ---: | ---: |
| `golden/01-minimal.xlsx` | 9 | 4,983 | 16,916 |
| `golden/02-formulas.xlsx` | 10 | 5,623 | 18,430 |
| `golden/03-styles.xlsx` | 9 | 5,451 | 20,522 |
| `golden/04-merges.xlsx` | 9 | 5,237 | 17,911 |
| `golden/05-conditional.xlsx` | 9 | 5,616 | 19,379 |
| `golden/06-table.xlsx` | 11 | 5,943 | 18,983 |
| `golden/07-chart-bar.xlsx` | 13 | 6,755 | 20,736 |
| `golden/08-chart-multi.xlsx` | 15 | 7,799 | 24,576 |
| `golden/09-images.xlsx` | 15 | 6,687 | 20,174 |
| `golden/10-comments.xlsx` | 12 | 6,478 | 20,777 |
| `golden/11-defined-names.xlsx` | 9 | 5,515 | 19,679 |
| `golden/12-panes-hidden.xlsx` | 11 | 6,445 | 21,050 |
| `golden/13-unicode.xlsx` | 9 | 5,490 | 20,100 |
| `golden/14-large-2000.xlsx` | 9 | 69,883 | 471,767 |
| `golden/15-mixed-complex.xlsx` | 17 | 8,934 | 25,301 |
| `golden/16-macro-flagged.xlsx` | 10 | 5,239 | 17,200 |
| `golden/17-embedded-ole.xlsx` | 14 | 6,714 | 19,188 |
| `golden/18-external-links.xlsx` | 12 | 6,224 | 18,789 |

## 경계·공격 문서 (`fixtures/xlsx/corrupt/`)

| 픽스처 | 기대 결과 | 내용 |
| --- | --- | --- |
| `corrupt/truncated.xlsx` | `INVALID_PACKAGE` | ZIP 후반부 절단 — 중앙 디렉터리 없음 |
| `corrupt/missing-content-types.xlsx` | `INVALID_PACKAGE` | 필수 파트 삭제 |
| `corrupt/bad-xml.xlsx` | `INVALID_PACKAGE` | XML 닫는 태그 손상 |
| `corrupt/dangling-relationship.xlsx` | `INVALID_PACKAGE` | 관계가 가리키는 styles.xml 삭제 |
| `corrupt/duplicate-relationship-id.xlsx` | `INVALID_PACKAGE` | 같은 rId 재사용 |
| `corrupt/path-traversal.xlsx` | `INVALID_PACKAGE` | ZIP Slip (../evil.xml) |
| `corrupt/xxe.xlsx` | `INVALID_PACKAGE` | DOCTYPE + 외부 엔티티 |
| `corrupt/zip-bomb.xlsx` | `LIMIT_EXCEEDED` | 전개 8MB 파트(압축 1,028x) — 기본 압축률 한도(200x)에서 전개 전 거부 |
| `corrupt/zip64.xlsx` | `INVALID_PACKAGE` | ZIP64 EOCD locator 존재 |
| `corrupt/duplicate-entry.xlsx` | `INVALID_PACKAGE` | 같은 이름 엔트리 2개 |
| `corrupt/encrypted-stub.xlsx` | `UNSUPPORTED_FEATURE` | 암호화 OOXML — 열기 거부 |
| `corrupt/not-a-zip.xlsx` | `INVALID_PACKAGE` | CSV를 .xlsx로 이름만 바꿈 |
| `corrupt/cfb-encrypted.xlsx` | `UNSUPPORTED_FEATURE` | CFB 시그니처 — 암호화 OOXML 컨테이너 |
