# R1.2 B-3 — 대형 문서 성능 기준선 하네스

- 합성 픽스처는 **커밋하지 않는다**(`tmp/r12-perf/`, gitignore). 커밋 대상: 생성기 `generate-fixtures.ts`, 메타 `fixtures-meta.json`, 브라우저 실측 증빙 `evidence/perf-browser-*.json`, 보고서 `R12_PERF_REPORT.md`, Playwright 스펙 `tests/e2e/r12-perf.spec.ts`.
- 결정론적 시드 `20261222`(등급별 `+0/1/2` 파생), 10/30/50 MiB ±5%, 모든 ZIP 파트의 비압축 크기 <64 MiB.
- XLSX/PPTX는 고엔트로피 텍스트로, DOCX는 본문 + 고엔트로피 미디어 파트(`word/media/r12-payload.jpeg`)로 목표 크기를 만든다. DOCX 10MB 순수 텍스트 단일 페이지는 프리뷰가 한 장에 1300문단을 모두 조판하다 Chromium 렌더러가 OOM으로 죽어(실측) 실제 대형 문서처럼 이미지 바이트를 포함하도록 했다.

## 재현

```bash
# 1) 생성기 — 50MB 등급은 힙 여유를 위해 NODE_OPTIONS 권장
NODE_OPTIONS=--max-old-space-size=2048 npx tsx docs/engineering-b/r12-perf/generate-fixtures.ts
#    → tmp/r12-perf/r12-{10mb,30mb,50mb}-{xlsx,docx,pptx}.*
#    → docs/engineering-b/r12-perf/fixtures-meta.json

# 2) 빌드
npm run build

# 3) 브라우저 실측(명시 실행 — 일반 npx playwright test 에서는 skip)
R12_PERF=1 R12_PERF_LABEL=r1-2-after \
  npx playwright test tests/e2e/r12-perf.spec.ts --workers=1 --grep "10mb xlsx"
#    → docs/engineering-b/r12-perf/evidence/perf-browser-r1-2-after.json
```

- 환경 변수: `R12_PERF=1`(필수 실행 게이트), `R12_PERF_LABEL`(증빙 파일 접미), `R12_PERF_DIR`(픽스처 경로 기본 `tmp/r12-perf`), `R12_PERF_DEBUG=1`(단계·페이지 콘솔/크래시 로그).
- 이 환경의 Playwright 실행에는 headless Chromium 라이브러리 경로가 필요했다:
  `PLAYWRIGHT_BROWSERS_PATH=/workspace/pw-browsers`, `LD_LIBRARY_PATH=/workspace/.pwlibs-root/usr/lib/x86_64-linux-gnu:/workspace/chromium-libs/usr/lib/x86_64-linux-gnu:/workspace/chromelibs/usr/lib/x86_64-linux-gnu:/workspace/libs/root/usr/lib/x86_64-linux-gnu`.
- Node 20/24 CLI·엔진 단독 측정은 Pickle A 소관 경계로 이번 B 실측에 포함하지 않았다(`NOT RUN` — Chromium 실측 안에 브라우저 내 엔진 비용 포함). Desktop `G10` 실기·실제 Office 상호운용은 별도 `NOT RUN`.
