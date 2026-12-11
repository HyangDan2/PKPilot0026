# WO-0002A — QA REPORT

**PKPilot0026 — Office Standalone** · Pickle A
작성 2026-12-11 · 대상 `feat/wo-0002-a` (`origin/beta` = `1bf4f74` 병합 후)

## 1. 요약

| 항목 | 결과 |
| --- | --- |
| `npm run typecheck` | **PASS** (packages · node driver · workbench) |
| `npx tsc -p apps/cli/tsconfig.json` | **PASS** |
| `npm test` | **298/298 PASS** (29 파일, 8.9 s) |
| `npm run build` | **PASS** (`index 398.27 kB / gzip 128.60 kB`) |
| `npm run test:e2e` | **18/18 PASS** (Chromium 160, B 스모크 포함) |
| SDK 스키마 오라클 | **6/6 valid** (픽스처 4 + 편집 산출물 2) |
| Gate A2 | **PASS** |

실행 환경: Node 20.18.1 (저장소 요구 ≥20.19 — CI는 20/24 매트릭스), Linux x64,
Playwright Chromium 160 (`--no-sandbox`, 컨테이너 라이브러리 경로 주입).

## 2. 테스트 인벤토리 (WO-0002A 신규 88건)

| 영역 | 파일 | 건수 | 검증 내용 |
| --- | --- | --- | --- |
| PPTX 슬라이드 구조 | `packages/pptx/test/structure.test.ts` | 12 | 추가/복제/삭제/순서, `sldIdLst`·관계·Override, 노트 복제·삭제, 미디어 보존, 마지막 슬라이드 보호 |
| PPTX 객체 | `packages/pptx/test/object-control.test.ts` | 24 | 텍스트 상자, `a:xfrm`(EMU·회전·0 제거·멱등), 텍스트 본문, 도형 삭제, 표 셀/행, 노트 편집·생성, 그림 alt/교체, 참조 |
| DOCX 문단·섹션 | `packages/docx/test/structure.test.ts` | 16 | 문단 조회/삽입/삭제/교체, rich content 거부, 섹션 조회·페이지 설정, 머리글/바닥글, 생성 결정론 |
| DOCX 표·그림 | `packages/docx/test/object-control.test.ts` | 9 | 셀/행 편집, 서식·헤더 행 보존, 이미지 조회·교체, 시그니처 검증 |
| 참조 | `tests/core/reference.test.ts` | 11 | 형식 왕복·키 순서 무관, pptx/docx 참조 수명주기, 이동/삭제 뒤 해석 |
| Gate A2 | `tests/core/gate-a2.test.ts` | 10 | 카탈로그↔바인딩, 공용 봉투, Capability, 두 포맷 종합 시나리오, 데이터 유실 0, 실패 무변경, B0.1 회귀 |
| CLI | `tests/core/cli.test.ts` | 10 (기존 4 + 신규 6) | `catalog`·`inspect`(pptx/docx)·`replace`·`exec`·`refs`/`resolve`·`create --format docx`·오류 코드 |

기존 회귀: A0·A1 148건 + B1 Vitest — 전부 PASS. B1 Playwright 18건도 PASS.

## 3. Gate A2 매트릭스

| 요구 | 방법 | 결과 |
| --- | --- | --- |
| PPTX 핵심 객체 제어 | 한 세션에서 슬라이드 3종 + 도형 3종 + 표 2종 + 노트 + 그림 2종 수행 → 재열기 | **PASS** |
| DOCX 핵심 객체 제어 | 문단 삽입/교체 + 섹션 페이지 + 표 셀 + 머리글 + 그림 교체 → 재열기 | **PASS** |
| Export / Reopen | `validate().ok`, 재내보내기 바이트 동일, 리비전 일치 | **PASS** |
| 이미지 유실 0 | `ppt/media/image2.png`·`word/media/image1.png` 바이트 비교 | **PASS** |
| 테이블 데이터 유실 0 | 편집 셀 외 텍스트·`w:shd`·`w:tblHeader`·`a:defRPr` 유지 | **PASS** |
| B0.1 Regression | PPTX 60/61 보존, DOCX 단일 파트, 생성 경로, No-op | **PASS** |
| 공용 계약 호환 | 카탈로그 21+15 함수 중 생성 함수 제외 전수 실행, 동일 봉투 | **PASS** |

## 4. 보존 실측 (파트 매니페스트 diff)

| 시나리오 | 변경 파트 | 비고 |
| --- | --- | --- |
| PPTX 런 편집 | `ppt/slides/slide3.xml` 1개 | 60/61 바이트 동일 |
| PPTX 슬라이드 추가 | `slideN.xml`, `_rels/slideN.xml.rels`, `presentation.xml`, `presentation.xml.rels`, `[Content_Types].xml` | 기존 슬라이드 0건 변경 |
| PPTX 슬라이드 복제(노트) | 신규 4파트 + `presentation.xml`·rels·Override | 원본·미디어 0건 변경 |
| PPTX 슬라이드 삭제 | 4파트 제거 + `presentation.xml`·rels·Override | 나머지 슬라이드 0건 변경, 미디어 보존 |
| PPTX 순서 변경 | `ppt/presentation.xml`만 | `sldId` 값 집합 불변 |
| PPTX 표 셀/행 | 대상 슬라이드 파트만 | 다른 셀 15개 텍스트·서식 유지 |
| PPTX 노트 편집 | 노트 파트 1개 | 슬라이드 파트 불변 |
| PPTX 그림 교체 | `ppt/media/image1.png`만 | image2 바이트 동일 |
| DOCX 문단/섹션 | `word/document.xml`만 | styles·numbering·footnotes·theme 불변 |
| DOCX 머리글 | `word/header1.xml`만 | header2·header3 바이트 동일 |
| DOCX 그림 교체 | `word/media/image1.png`만 | document.xml의 `r:embed="rId12"` 유지 |

## 5. 결정론

| 검사 | 결과 |
| --- | --- |
| DOCX `createDocx` 같은 spec 2회 | **동일 바이트** (`docProps/core.xml` 시각 고정) |
| DOCX 생성 → 열기 → No-op export | 입력 바이트 동일 |
| DOCX 편집 → 저장 → 재열기 → 재저장 | 동일 바이트 |
| PPTX 생성 2회 | 동일 바이트 |
| PPTX 편집 → 저장 → 재열기 → 재저장 | 동일 바이트 |
| `pptx.shape.setGeometry` 같은 값 재실행 | `changedParts: []`, 리비전 불변 |

## 6. 스키마 오라클 (Open XML SDK 0.0.5)

`npx tsx docs/engineering-a/wo-0002/tools/validate-fixtures.ts --edited`

| 파일 | 결과 |
| --- | --- |
| `fixtures/pptx/complex-deck.pptx` | valid |
| `fixtures/pptx/base-deck.pptx` (axId 6건 정규화 후) | valid |
| `fixtures/docx/complex-report.docx` | valid |
| `fixtures/docx/base-report.docx` | valid |
| 편집 산출물 PPTX (슬라이드 추가·복제·삭제 + 도형/표/노트) | valid |
| 편집 산출물 DOCX (문단·섹션·표·머리글) | valid |

정규화 전 `base-deck.pptx`는 `c:axId val="-2068027336"` 등 6건으로 invalid였다(§7 원인·결정).

## 7. base-deck 정규화 검증

- 변경 전: invalid 6 — `Sch_AttributeValueDataTypeDetailed`, xpath
  `/c:chartSpace/c:chart/c:plotArea/c:{barChart,catAx,valAx}/c:axId`·`c:crossAx`.
- 보정: 음수 → 절대값 6건 (`2226939960`·`2180972856` 계열). `c:axId`↔`c:crossAx` 참조 일관성 유지.
- 변경 후: **valid**. 파트 58개 유지, 텍스트·관계 불변(차트 XML 속성 6개만).
- 재현: `npx tsx docs/engineering-a/wo-0002/tools/normalize-axid.ts fixtures/pptx/base-deck.pptx`
  (이미 정규화된 파일에는 “변경 없음”).
- B 회신: `docs/engineering-a/wo-0002/HANDOFF_TO_B.md` §6.

## 8. 오류·경계 검증

- 실패 8경로(없는 슬라이드/도형/셀/섹션, 포맷 불일치, 스키마 위반, ref+로케이터 동시 지정,
  마지막 행/슬라이드) → 전부 `ok:false`, `meta.changedParts: []`, 매니페스트 동일.
- `tests/core/purity.test.ts` — DOM·`node:*`·`fs`·`window`·`document`·`process`·`Buffer` 위반 0.
- `tests/core/offline.test.ts`(B) — 엔진 소스에 네트워크 호출 0.
- CLI 손상 입력 → 종료 코드 65 + `INVALID_PACKAGE`.

## 9. 미검증 (NOT RUN) — PASS로 간주하지 않음

| 항목 | 이유 | 다음 단계 |
| --- | --- | --- |
| 실제 Microsoft PowerPoint/Word 재열기 | 환경에 Office 없음 | WO-0004A·PO UAT |
| Tauri WebView 실행 | WO-0005A 범위 | WO-0005A |
| Node/브라우저 실행 동등성(해시 대조) | 이번 범위는 B E2E로 갈음 | WO-0005A A503 |
| 렌더 프리뷰 대조 | preview 라이브러리 미도입(B2) | B2/0004A |
| 15종 이상 골든 픽스처 | WO-0004A A409 | WO-0004A |

## 10. 실행 로그 요약

```
Test Files  29 passed (29)
     Tests  298 passed (298)
  Duration  8.97s
```

```
18 passed (17.2s)   # Playwright, Chromium 160
```

```
▶ A 픽스처 스키마 오라클 (ooxml-validate 0.0.5)
  ✓ 6건 모두 valid
```

```
▶ Open XML SDK 스키마 오라클 (npm run qa:ooxml, B)
  ✓ 긍정 3 · 부정 1 통과
```
