# WO-0001B 통합 리포트

| 항목 | 값 |
| --- | --- |
| 저장소 | `https://github.com/HyangDan2/PKPilot0026` |
| PR | [#8 feat(wo-0001b): 브라우저 XLSX 엔진 · 실동작 워크벤치 · PPTX/DOCX 배선 (Gate B1)](https://github.com/HyangDan2/PKPilot0026/pull/8) |
| 베이스 / 헤드 | `beta` `2bd5d91` ← `feat/wo-0001-b` |
| 머지 방식 | Squash |
| 배포 | GitHub Pages, `beta` 푸시 트리거 |

---

## 1. 브랜치 흐름

```
main    e3992cc  (불변)
  └─ beta  136361f  WO-0000B 마감
        └─ 950abd6  WO-0000A Gate A0 (Pickle A) — 계약 v0.2.0 · OPC · PPTX/DOCX
             └─ 7941131  WO-0001A Gate A1 (Pickle A) — 계약 0.2.1 · 도형 인벤토리 · text.replace
                  └─ 2bd5d91  WO-0001A 최종 SHA 기록 (#7)
                       └─ feat/wo-0001-b  (2bd5d91 위로 동기화)
                  1) feat(xlsx): 브라우저 XLSX 엔진 — OPC 리더/라이터·스타일·수식·탐지·명령 계층
                  2) feat(workbench): 새 워크북·열기(파일/드롭)·셀 편집·저장·명령 패널
                  3) test(xlsx): 픽스처·단위 테스트·오프라인 가드·Playwright E2E
                  4) docs(wo-0001b): 엔지니어링·QA·통합·인수인계 리포트
                  5) feat(integration): 계약 v0.2.0 세션 · PPTX/DOCX 배선 · ooxml 오라클 · CI
                  → PR → squash merge → beta
```

`main`은 손대지 않았다. 배포는 `beta` 푸시로만 일어난다.

## 2. 리베이스 (A 머지 2회)

- A가 `beta`에 `950abd6`(A0), `7941131`(A1), `2bd5d91`(A1 최종 SHA)을 머지해 작업 브랜치를
  세 번 동기화했다. A1은 계약에 **추가만** 했고(`CONTRACT_VERSION 0.2.1`, `ObjectKind 'table'` 등)
  B 코드 수정 없이 typecheck·210 테스트·18 E2E·오라클이 그대로 통과했다.
- 충돌 1건: `fixtures/README.md`(A의 pptx/docx 픽스처 표 vs B의 xlsx 픽스처 행) — 양쪽을 합쳐 해소.
- `package-lock.json`은 리베이스 후 `npm install`로 재생성, 이어 `npm ci` 클린 설치 확인.

## 3. 파일 규모

| 구분 | 내용 |
| --- | --- |
| 신규(엔진) | `packages/xlsx/src/browser/` 11파일, `src/session.ts`, `src/schemas.ts` |
| 신규(테스트) | `packages/xlsx/test/browser-*.test.ts`, `session.test.ts`, `tests/core/offline.test.ts`, `tests/e2e/workbench-xlsx.spec.ts`, `workbench-office.spec.ts` |
| 신규(픽스처) | `fixtures/xlsx/browser-workbook.xlsx`(5,281 B, SDK valid) · `.json` |
| 신규(도구·CI) | `scripts/ooxml-oracle.ts`, `.github/workflows/ooxml-nightly.yml`, `ci.yml` `ooxml` 잡 |
| 수정(워크벤치) | `App.tsx`, `components/*`(8), `lib/{format,office,document-id}.ts`, `styles/app.css`, `vite.config.ts`, `tsconfig.json` |
| 수정(설정·문서) | `package.json`(스크립트·의존성), `package-lock.json`, `README.md`, `fixtures/README.md`, `packages/xlsx/README.md`, `tests/core/scaffold.test.ts` |
| 신규(문서) | `docs/engineering-b/wo-0001/*` 4종 |

Pickle A 소유 영역은 수정하지 않았다:
`git diff --stat origin/beta -- packages/contracts packages/core packages/opc packages/pptx packages/docx apps/cli adapters/mcp` → **빈 결과**.

## 4. 의존성

| 패키지 | 버전 | 라이선스 | 도입 | 비고 |
| --- | --- | --- | --- | --- |
| `fflate` | 0.8.4 | MIT | A(`opc`) · B(`xlsx`) | 동일 버전 hoist |
| `fast-xml-parser` | 5.12.1 | MIT | A(`opc`) · B(`xlsx`) | 동일 |
| `pptxgenjs` | 4.0.1 | MIT | A(`pptx/create`) | 지연 청크 |
| `docx` | 9.16.2 | MIT | A(`docx/create`) | 지연 청크 |

## 5. CI 실행 기록

| 실행 | 트리거 | 결과 | 비고 |
| --- | --- | --- | --- |
| [48804005736](https://github.com/HyangDan2/PKPilot0026/actions/runs/48804005736) | PR #8 synchronize | **SUCCESS** | `typecheck·test·build (Node 20)` 33s · `(Node 24)` 38s · `Playwright smoke` 44s |
| [48804006348](https://github.com/HyangDan2/PKPilot0026/actions/runs/48804006348) | PR #8 (ooxml workflow) | **SUCCESS** | `schema oracle (Node 24)` 12s — 긍정 3 valid · 부정 1 invalid |

`ooxml` 잡은 Node 24에서 `npm run qa:ooxml`을 돌린다(최초 실행 시 바이너리 ~40 MB 다운로드).
워크플로 파일(`ooxml-nightly.yml`)은 GitHub App에 `workflows` 권한이 없어(푸시 403)
**사용자 웹 세션 커밋**(`49e9a7e`)으로 올렸다(WO-0000B와 같은 절차). 이후 일반 커밋은 App 푸시로 처리했다.

## 6. Pages 배포·라이브 검증

| 항목 | 결과 |
| --- | --- |
| 머지 | PR #8 squash `44fc8bb` → PR #9 정리 `98499b0` (최종 `beta`) |
| 배포 실행 | [48804636206](https://github.com/HyangDan2/PKPilot0026/actions/runs/48804636206)(#8) · [48805456611](https://github.com/HyangDan2/PKPilot0026/actions/runs/48805456611)(#9) 모두 **SUCCESS** |
| URL | **https://hyangdan2.github.io/PKPilot0026/** |
| HTTP | **200** (`curl -L`), 번들 `assets/index-Ew_5EH05.js` 로드 |
| 화면 | XLSX: 시트 4개·수식 15개 계산값 표시(55,470,000 · 28.2%), 수식줄 `=SUM(B2:E2)`, 탐색기 Pickle A 패키지 `v0.2.1`/`PartStore`/`엔진 연결`, 검사기 Gate B1 **전 항목 PASS(B108 포함)** |
| 명령 패널 라이브 | `probe-package` 실행 → **OK 65 ms**, `xl/workbook.xml`, 파트 12개, 7,636 bytes, partNames 12개 전부 표시 |
| B108 라이브 | **새 PPTX** → pptxgenjs 지연 청크 로드 → 2슬라이드 덱(24파트·객체 9: slide 2·shape 3·run 4) 생성, 슬라이드 2 도형 트리·런 3개 표시, 저장 라벨 `저장` |
| 콘솔 오류 | 0건(E2E 및 라이브 확인) |
| 스크린샷 | `downloads/pkpilot0026_wo0001b_workbench.png`(1440×860) · `_command.png` · `_dark.png` · `_office.png` |

## 7. 최종 상태

- `main` = `e3992cc` (불변)
- `beta` = WO-0001B squash 머지 `44fc8bb` + 정리 머지 `98499b0` (+ 본 문서 커밋)
- Pages 소스: GitHub Actions, 배포 브랜치 `beta`
- `feat/wo-0001-b`: 머지 후 삭제
- B108: **PASS** — Pickle A PPTX/DOCX 엔진 배선 완료(런 텍스트 편집·저장·생성)
- 남은 것: 실물 오피스 렌더 대조, 렌더 프리뷰(pptx-preview), 대용량 가상화, A 픽스처 스키마 결함 처리,
  A1의 도형/표 인벤토리(`PptxShapeView`)·`pptx.text.replace` UI 노출(WO-0002 통합에서)
