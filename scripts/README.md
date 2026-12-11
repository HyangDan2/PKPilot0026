# scripts

| 파일 | 용도 |
| --- | --- |
| `live-shot.mjs` | 배포된 워크벤치(기본 `https://hyangdan2.github.io/PKPilot0026/`)를 열어 HTTP 상태·제목·시트 수·콘솔 오류를 확인하고, 데스크톱 라이트/다크·모바일 스크린샷을 `downloads/`에 저장한다. |

```bash
npm run build            # 로컬 확인 시 (preview 서버 필요)
node scripts/live-shot.mjs
```

브라우저 실행에 Playwright Chromium을 쓰므로 `npx playwright install chromium`이 필요하다.
