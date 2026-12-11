# scripts

| 파일 | 용도 |
| --- | --- |
| `live-shot.mjs` | 배포된 워크벤치(기본 `https://hyangdan2.github.io/PKPilot0026/`)를 열어 HTTP 상태·제목·시트 수·콘솔 오류를 확인하고, 데스크톱 라이트/다크·모바일 스크린샷을 `downloads/`에 저장한다. |
| `ooxml-oracle.ts` | XLSX 산출물의 Open XML SDK 스키마 오라클(B 소유, `npm run qa:ooxml`). |
| `build-golden-fixtures.py` | WO-0004A 골든·비정상 픽스처 생성기 (`npm run fixtures:golden`). python-pptx/python-docx로 `fixtures/pptx/golden`·`fixtures/docx/golden`·`fixtures/corrupt`를 다시 만든다. 자세한 목록은 `fixtures/GOLDEN_INVENTORY.md`. |

```bash
npm run build            # 로컬 확인 시 (preview 서버 필요)
node scripts/live-shot.mjs
```

브라우저 실행에 Playwright Chromium을 쓰므로 `npx playwright install chromium`이 필요하다.
