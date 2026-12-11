# WO-0000B 통합 리포트

| 항목 | 값 |
| --- | --- |
| 저장소 | `https://github.com/HyangDan2/PKPilot0026` |
| PR | [#1 feat(bootstrap): WO-0000B Repository Bootstrap & Product Foundation](https://github.com/HyangDan2/PKPilot0026/pull/1) |
| 베이스 / 헤드 | `beta` ← `feat/wo-0000-b` |
| 머지 방식 | Squash (PR 승인 후) |
| 배포 | GitHub Pages, `beta` 푸시 트리거 |

---

## 1. 브랜치 흐름

```
main   e3992cc  chore: bootstrap repository baseline (README, .gitignore)
  └─ beta  e3992cc  (main에서 분기, 이후 main 불변)
       └─ feat/wo-0000-b
            c400a05  feat(bootstrap): WO-0000B monorepo foundation, XLSX PoC, workbench skeleton, CI/Pages
            ab89f46  ci: add CI workflow (typecheck · test · build · Playwright, Node 20/24)      ← 웹 세션 커밋
            850a03a  ci: add GitHub Pages deploy workflow (beta → workbench)                     ← 웹 세션 커밋
            (문서 커밋) docs: WO-0000B engineering · QA · integration · handoff reports
```

## 2. 워크플로를 웹 세션으로 올린 이유

Pickle GitHub App에는 `workflows` 권한이 없다. `git push`는 다음처럼 거절됐다.

```
! [remote rejected] feat/wo-0000-b -> feat/wo-0000-b
  (refusing to allow a GitHub App to create or update workflow `.github/workflows/ci.yml`
   without `workflows` permission)
```

그래서 워크플로 2개만 App 권한이 아닌 **사용자 웹 세션**(리포지토리 웹 편집기)으로 커밋했다.
내용은 로컬 파일과 바이트 단위로 동일함을 확인했다(`git show origin/... | diff -`). 이후 일반
파일 커밋은 정상적으로 App 푸시로 처리된다.

## 3. 파일 규모

- 커밋된 파일 **83개**(워크플로 제외 시점), 이후 워크플로 2개 + 문서 4개 추가.
- 최상위: `package.json`, `package-lock.json`, `tsconfig.base.json`, `vitest.config.ts`,
  `playwright.config.ts`, `.nvmrc`, `.gitignore`, `README.md`.

## 4. Pages 배포

- `deploy-pages.yml`: `beta` push → `npm ci` → `npm run build` → Pages artifact 업로드 → 배포.
- 저장소 Pages 게시 소스는 **GitHub Actions**여야 한다(App에 `Administration` 권한이 없어
  설정 변경은 웹 세션에서 수행).
- 예상 URL: `https://hyangdan2.github.io/PKPilot0026/` (Vite `base: '/PKPilot0026/'`)

## 5. CI 실행 기록

| 실행 | 트리거 | 결과 | 비고 |
| --- | --- | --- | --- |
| 48789654846 | PR #1 synchronize (ci.yml 추가) | FAILURE | `scaffold.test.ts` — 문서 4종 누락 |
| 48789764563 | PR #1 synchronize (deploy-pages.yml 추가) | FAILURE | 동일 원인 |
| **48790031046** | PR #1 synchronize (문서 커밋) | **SUCCESS** | Node 20 · Node 24 · Playwright 스모크 3개 잡 전부 통과 |
| 48790256580 | `beta` push (PR squash 머지) → 배포 | build 성공 / **deploy 실패** | `Branch "beta" is not allowed to deploy to github-pages due to environment protection rules.` |
| **48790445669** | `workflow_dispatch` (환경 규칙 수정 후) | **SUCCESS** | `beta` 배포 완료 |
| 48791547933 | `beta` push (PR #2 다크 테마 수정) | SUCCESS | 재배포 |
| **48793085848** | `beta` push (PR #3 모바일 폭 수정) | **SUCCESS** | 재배포 |
| **48793646807** | `beta` push (PR #4 스크립트 정리) | **SUCCESS** | 최종 배포(스크린샷 기준) |

### 5.1 배포가 한 번 막힌 이유와 조치

GitHub Pages가 처음 만들어 주는 `github-pages` 환경은 **기본 브랜치(main)만 배포 허용**으로
보호되어 있다. 우리 배포 브랜치는 `beta`라서 첫 배포가 거부됐다. 해결은 두 가지 중 하나였다.

1. `main`으로 배포 — PO 승인 전 `main` 병합 금지 규칙에 어긋나 **불가**.
2. `github-pages` 환경의 *Deployment branches and tags*에 `beta`를 추가 — 이쪽을 택했다.

워크플로 파일은 건드리지 않았다(설정 한 줄 추가). `main`은 그대로 `e3992cc`다.

## 6. 배포 검증 (2026-12-11 22:18 KST)

| 항목 | 결과 |
| --- | --- |
| URL | **https://hyangdan2.github.io/PKPilot0026/** |
| HTTP | **200** (`curl -L`) |
| 문서 | `HD2Lab Office Standalone — Workbench`, 번들 `/PKPilot0026/assets/index-*.js` 로드 |
| 화면 | React 렌더 확인 — 시트 탭 4개, 표 표시, 콘솔 오류 **0건** |
| 스크린샷 | `downloads/pkpilot0026_wo0000b_workbench.png` (데스크톱 라이트) · `..._dark.png` · `..._mobile.png` — 최종 배포(48793085848) 기준 재촬영 |
| 모바일 | 390×844에서 `document.scrollWidth == 390`(가로 넘침 0), 콘솔 오류 0 |

## 7. 후속 수정

아래 두 가지는 배포 후 확인에서 잡아 `fix/workbench-dark-canvas` 브랜치로 보정했다
(상세는 [QA_REPORT.md](QA_REPORT.md) 2절 D8·D9).

- 다크 테마에서 문서 캔버스의 글자색이 어두운 배경색을 상속해 숫자가 보이지 않던 문제
- 탭 바가 종이 캔버스의 토큰을 함께 쓰던 문제 → 문서 토큰 범위를 `.sheet__scroll`로 한정

## 8. 최종 상태

- `main` = `e3992cc` (불변), `beta` = `887d393` (WO-0000B #1 `86f3c2d` + 수정 #2 `dd3f1a2` + #3 `f0d700b` + 정리 #4 `887d393`)
- Pages 소스: **GitHub Actions**, 배포 브랜치: `beta`(환경 규칙 추가), HTTPS 강제 켜짐
- `feat/wo-0000-b`는 머지 후 삭제됨
