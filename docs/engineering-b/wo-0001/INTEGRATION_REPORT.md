# WO-0001B 통합 리포트

| 항목 | 값 |
| --- | --- |
| 저장소 | `https://github.com/HyangDan2/PKPilot0026` |
| PR | [#5 feat(wo-0001b): 브라우저 XLSX 엔진 · 실동작 워크벤치 · E2E](https://github.com/HyangDan2/PKPilot0026/pull/5) |
| 베이스 / 헤드 | `beta` `136361f` ← `feat/wo-0001-b` |
| 머지 방식 | Squash |
| 배포 | GitHub Pages, `beta` 푸시 트리거 |

---

## 1. 브랜치 흐름

```
main   e3992cc  (불변)
  └─ beta  136361f  WO-0000B 마감
       └─ feat/wo-0001-b
            (1) feat(xlsx): 브라우저 XLSX 엔진 — OPC 리더/라이터·스타일·수식·탐지·명령 계층
            (2) feat(workbench): 새 워크북·열기(파일/드롭)·셀 편집·저장·명령 패널
            (3) test(xlsx): 픽스처·단위 테스트·오프라인 가드·Playwright E2E
            (4) docs(wo-0001b): 엔지니어링·QA·통합·인수인계 리포트
            → PR #5 → squash merge → beta
```

`main`은 손대지 않았다. 배포는 `beta` 푸시로만 일어난다.

## 2. 파일 규모

| 구분 | 내용 |
| --- | --- |
| 신규(엔진) | `packages/xlsx/src/browser/` 11파일 |
| 신규(테스트) | `packages/xlsx/test/browser-*.test.ts` 2, `tests/core/offline.test.ts`, `tests/e2e/workbench-xlsx.spec.ts` |
| 신규(픽스처) | `fixtures/xlsx/browser-workbook.xlsx`(5,281 B) · `.json` |
| 수정(워크벤치) | `App.tsx`, `components/*`(7), `lib/format.ts`, `styles/app.css` |
| 수정(설정·문서) | `package.json`(의존성·스크립트), `package-lock.json`, `README.md`, `fixtures/README.md`, `tests/core/scaffold.test.ts` |
| 신규(문서) | `docs/engineering-b/wo-0001/*` 4종, `packages/xlsx/README.md` |

Pickle A 소유 영역(`packages/{contracts,core,opc,pptx,docx}`, `apps/cli`, `adapters/mcp`)은
한 줄도 수정하지 않았다(`git diff --stat origin/beta -- packages/contracts packages/core packages/opc packages/pptx packages/docx apps/cli adapters/mcp` 결과 비어 있음).

## 3. 의존성 변경

| 패키지 | 버전 | 라이선스 | 용도 |
| --- | --- | --- | --- |
| `fflate` | 0.8.4 | MIT | OPC ZIP 읽기/쓰기(브라우저·Node 동일 코드) |
| `fast-xml-parser` | 5.12.1 | MIT | SpreadsheetML/OPC 파트 파싱 |

기존 `exceljs` 4.4.0(MIT)은 Node 교차 검증 드라이버로 유지한다(브라우저 번들에 포함되지 않음 —
워크벤치 별칭은 `src/index.ts`만 가리킨다).

## 4. CI 파이프라인

`.github/workflows/ci.yml`은 변경하지 않았다.

- `quality`: Node **20·24** 매트릭스에서 `npm ci → typecheck → test → build` (+ Node 20 산출물 업로드)
- `e2e`: Chromium 설치 후 `npm run build → npm run test:e2e`

## 5. CI 실행 기록

| 실행 | 트리거 | 결과 | 비고 |
| --- | --- | --- | --- |
| _PR #5 첫 실행_ | PR synchronize | 기록 예정 | Node 20/24 + Playwright |
| _PR #5 최종_ | PR synchronize | 기록 예정 | 69 unit · 12 e2e |

## 6. Pages 배포·라이브 검증

| 항목 | 결과 |
| --- | --- |
| 배포 실행 | 기록 예정 |
| URL | **https://hyangdan2.github.io/PKPilot0026/** |
| HTTP | 기록 예정 |
| 화면 | 기록 예정(시트 탭·수식줄·명령 패널) |
| 콘솔 오류 | 기록 예정 |
| 스크린샷 | `downloads/pkpilot0026_wo0001b_workbench.png`(+`_command`, `_dark`, `_mobile`) |

## 7. 최종 상태

- `main` = `e3992cc` (불변)
- `beta` = WO-0001 squash 머지 커밋
- Pages 소스: GitHub Actions, 배포 브랜치 `beta`
- `feat/wo-0001-b`: 머지 후 삭제
- B108: **BLOCKED** — Pickle A `packages/pptx` 구현 대기
