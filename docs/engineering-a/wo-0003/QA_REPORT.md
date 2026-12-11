# WO-0003A — QA REPORT

**PKPilot0026 — Office Standalone** · Pickle A
작성 2026-12-12 · 대상 `feat/wo-0003-a` (`origin/beta` = `6de8789`)

## 1. 요약

| 항목 | 결과 |
| --- | --- |
| `npm run typecheck` | **PASS** (packages · node driver · workbench) |
| `npx tsc -p apps/cli/tsconfig.json` | **PASS** |
| `npm test` | **395/395 PASS** (38 파일, 최종 `beta`) — WO-0003A 신규 **54건** |
| `npm run build` | **PASS** (workbench production build) |
| `npm run test:e2e` | **18/18 PASS** (Chromium 160, B 스모크 포함) |
| SDK 스키마 오라클 | **6/6 valid** (픽스처 4 + WO-0003A 편집 산출물 2) |
| Gate A3 | **PASS** |

**병합 후 통합 검증**: `beta@676ce1d`(PR #16)에는 B의 WO-0002B(`e8bd8c1`)가 함께 들어 있다.
해당 트리에서 **394/394**, 하드닝 PR #19 머지 후 `beta@2c5930a`에서 **395/395 PASS**(A 352 + B 43),
`npm run typecheck`(packages/workbench) PASS, CLI typecheck PASS. GitHub Actions `CI`(Node 20/24 typecheck·test·build + Playwright),
`OOXML Schema Oracle`, `Deploy Workbench (GitHub Pages)` 모두 **success**.

실행 환경: Node 22.16.0 (CI는 20/24 매트릭스), Linux x64, Playwright Chromium 160
(`LD_LIBRARY_PATH=/workspace/.libs:/workspace/.libs/extra:/workspace/.libs/debs`, `--no-sandbox`).

## 2. 테스트 인벤토리 (WO-0003A 신규 53건)

| 영역 | 파일 | 건수 | 검증 내용 |
| --- | --- | --- | --- |
| PPTX 고급 | `packages/pptx/test/advanced.test.ts` | 11 | layout.inspect(master/layout/theme/placeholder), materialize 보존, 차트 inspect/setSeries/setTitle, 차트+워크북 분리 복제, cross-run, 템플릿 fill/missing fail, 참조 moved/invalidated |
| DOCX 고급 | `packages/docx/test/advanced.test.ts` | 8 | 머리글/바닥글 파트 생성·재사용·제거, 다단·페이지 번호, cross-run, 본문+바닥글 템플릿, 참조 moved/invalidated |
| 배치·트랜잭션 | `tests/core/transaction.test.ts` | 10 | all-or-nothing 롤백·skipped, best-effort, 객체/파트 충돌, 배치 Undo 1단위, 스테이징·커밋·abort·STALE_REVISION, redo 스택 |
| 참조 수명주기 | `tests/core/reference-lifecycle.test.ts` | 7 | unknown/valid/moved/ambiguous, 장부 비덮어쓰기·rebind, canonicalRef 편집, PPTX partName 안정성 |
| Gate A3 | `tests/core/gate-a3.test.ts` | 11 | 카탈로그·바인딩, Capability Inventory, CommandResult, PPTX/DOCX 복합 시나리오, 롤백·Undo/Redo, 참조, A1/A2 회귀, 실패 무변경 |
| CLI | `tests/core/cli.test.ts` | +6 (10→16) | capability·layout·chart·batch(65)·tx run 커밋/abort·check |

기존 회귀: A0·A1·A2 298건 + B1 Vitest 전부 PASS. B1 Playwright 18건도 PASS.

계약 버전 표기 갱신에 따라 `tests/core/contract.test.ts`(버전·CC 목록), `tests/core/gate-a2.test.ts`(버전),
`tests/core/cli.test.ts`(catalog 버전)의 **상수 단언만** 0.4.0/CC-13으로 갱신했다. 동작 단언은 변경하지 않았다.

## 3. Gate A3 매트릭스

| 요구 | 방법 | 결과 |
| --- | --- | --- |
| PPTX 복합 객체 제어 | materialize 슬라이드 + 차트 캐시/제목 + 도형 + cross-run + 표 + 노트 → 재열기 | **PASS** |
| DOCX 복합 객체 제어 | 문단 + 다단 + 페이지 번호 + 방향/크기 + 머리글 생성 + 표 + 템플릿 → 재열기 | **PASS** |
| Batch Execution | all-or-nothing 3명령(1실패) 롤백·skipped, best-effort 2성공/1실패, 객체·파트 충돌 | **PASS** |
| Transaction Rollback | apply 실패 → 이전 스테이징 유지, abort → 시작 매니페스트 동일, 외부 변경 STALE_REVISION | **PASS** |
| Undo / Redo | 커밋 1단위 Undo·Redo, undo 후 매니페스트 원복, redo 재적용, 변경 파트 보고 | **PASS** |
| Stable Reference | valid/moved(canonicalRef)/invalidated(not-found·ambiguous)/unknown, 재편집 | **PASS** |
| 기존 기능 Regression | 298 기존 테스트 + 60/61 파트 보존 + No-op + 객체 제어 | **PASS** |

## 4. 보존 실측 (파트 매니페스트 diff)

| 시나리오 | 변경 파트 | 비고 |
| --- | --- | --- |
| PPTX 런 편집 | `ppt/slides/slide3.xml` | 60/61 바이트 동일 |
| PPTX layout materialize | 신규 슬라이드·rels + `presentation.xml`·rels·Override | 마스터·레이아웃·테마 변경 0 |
| PPTX 차트 시리즈/제목 | `ppt/charts/chart1.xml` | 임베디드 xlsx 바이트 동일, `c:f` 유지 |
| PPTX 차트 복제 | 신규 `chart2.xml`·rels·`…_chart2.xlsx` + 슬라이드·rels | 원본 `chart1.xml` 바이트 동일 |
| PPTX cross-run | `ppt/slides/slide3.xml` | 런Span ≥2, 다른 파트 0 |
| DOCX 머리글 생성 | `word/document.xml`·`document.xml.rels`·`[Content_Types].xml` + `footer2.xml` | styles·numbering·footnotes·theme 0 |
| DOCX 머리글 제거 | `word/document.xml`·rels | `footer1.xml` 바이트 보존 |
| DOCX 다단·페이지 번호 | `word/document.xml` | `<w:cols>`·`<w:pgNumType>`만 추가 |
| DOCX 템플릿 | `word/document.xml`(+ 토큰 있는 머리글 파트) | 스타일 파트 0 |

## 5. 결정론·멱등

| 검사 | 결과 |
| --- | --- |
| 편집 → 재열기 → 재저장 | 두 포맷 동일 바이트 |
| Undo → 내보내기 | 직전 커밋 매니페스트 동일 |
| Transaction abort → 내보내기 | 시작 매니페스트 동일 |
| Batch 롤백 → 내보내기 | 시작 매니페스트 동일 |
| `chart.setSeries` 같은 값 재실행 | 변경 파트 0 |
| No-op export | 입력 바이트와 완전 동일(두 포맷) |

## 6. 스키마 오라클 (Open XML SDK 0.0.5)

`npx tsx docs/engineering-a/wo-0003/tools/validate-wo-0003.ts`

| 파일 | 결과 |
| --- | --- |
| `fixtures/pptx/complex-deck.pptx` | valid |
| `fixtures/pptx/base-deck.pptx` | valid |
| `fixtures/docx/complex-report.docx` | valid |
| `fixtures/docx/base-report.docx` | valid |
| 편집 산출물 PPTX (materialize·차트 시리즈/제목·cross-run·차트 분리 복제) | valid |
| 편집 산출물 DOCX (머리글 생성·다단·페이지 번호·템플릿·표) | valid |

## 7. 오류·경계 검증

- 실행 실패: 차트 아닌 도형, 없는 차트 슬라이드, 없는 트랜잭션, 없는 섹션 참조 제거, 없는 섹션 다단,
  없는 파트 템플릿 → 전부 `ok:false` + `meta.changedParts: []` + 매니페스트 동일.
- 배치: 첫 실패에서 복원, `skipped` 보고, `BATCH_CONFLICT`는 아무것도 쓰지 않는다.
- 트랜잭션: commit/abort 후 재사용 `INVALID_REQUEST`, 중간 외부 변경 `STALE_REVISION`.
- 템플릿 `missing: fail` → `TARGET_NOT_FOUND`, 문서 무변경.
- `tests/core/purity.test.ts` — DOM·`node:*`·`fs`·`window`·`document`·`process`·`Buffer` 위반 0
  (`core/batch.ts`·`core/transaction.ts`·`core/reference-lifecycle.ts` 포함).
- `tests/core/offline.test.ts`(B) — 엔진 소스 네트워크 호출 0.
- CLI: 손상 파일 65, 배치 미커밋 65, tx abort 65, 잘못된 요청 JSON 64.

## 8. 미검증 (NOT RUN) — PASS로 간주하지 않음

| 항목 | 이유 | 다음 단계 |
| --- | --- | --- |
| 실제 Microsoft PowerPoint/Word 재열기 | 환경에 Office 없음 | WO-0004A·PO UAT |
| Tauri WebView 실행 | WO-0005A 범위 | WO-0005A |
| Node/브라우저 실행 동등성(해시 대조) | 이번 범위는 B E2E로 갈음 | WO-0005A A503 |
| 차트 임베디드 워크북 동기화 | 캐시만 갱신(의도) | WO-0004A A404 |
| 15종 이상 골든 픽스처 | WO-0004A A409 | WO-0004A |
| B 워크벤치의 새 함수 UI 배선 | B 소유 | B 통합 |

## 9. 실행 로그 요약

```
Test Files  38 passed (38)
     Tests  395 passed (395)
  Duration  24.3s
```

```
18 passed (15.1s)   # Playwright, Chromium 160
```

```
▶ WO-0003A 스키마 오라클 (ooxml-validate 0.0.5)
  ✓ 6건 모두 valid
```

```
▶ Open XML SDK 스키마 오라클 (npm run qa:ooxml, B)
  ✓ 긍정 3 · 부정 1 통과
```
