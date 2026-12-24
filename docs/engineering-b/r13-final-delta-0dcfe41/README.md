# R1.3 FINAL delta — beta@0dcfe41 live GitHub Pages smoke 증적

- **Live URL**: https://hyangdan2.github.io/PKPilot0026/
- **배포 SHA (`beta`)**: `0dcfe41b7988d103f5c2c659e2641f512c54e936` (PR #85 exact head, fast-forward)
- **배포 workflow run**: https://github.com/HyangDan2/PKPilot0026/actions/runs/51506250437 (build+deploy success)
- **번들**: `assets/index-C9kvBqW5.js` · `assets/index-DYit2NGF.css` (로컬 dist와 동일 해시), `.map` 404, `sourceMappingURL` 0
- **롤백 SHA**: `b77d68f7305f38f32dc3922a6ea898d581b96c06` (이전 `917c55264cae90a409170f6de6dfdfa79c7de24b`, `acf194da6d46b0f2c3426d0470e223d8966a5405`)
- **검증 환경**: Playwright headless Chromium 1440×900, 2026-12-24 (KST), 라이브 URL 대상
- **결과**: 8/8 step PASS · 콘솔/페이지 오류 0 · 외부 요청 0

## 증적 파일

| 파일 | 내용 |
|---|---|
| `r13_beta_0dcfe41_smoke.json` | 단계별 smoke 결과 JSON (PASS 8 / FAIL 0) |
| `r13_beta_0dcfe41_saved.xlsx` | 편집→저장 download 산출물 (4,447 bytes) |
| `screenshots/r13_beta_0dcfe41_home.png` | 라이브 초기 화면 |
| `screenshots/r13_beta_0dcfe41_xlsx_selection.png` | XLSX 행·열 머리글 전체 선택 |
| `screenshots/r13_beta_0dcfe41_xlsx_context_menu.png` | 행 머리글 우클릭 컨텍스트 메뉴(행 삽입/행 삭제) |
| `screenshots/r13_beta_0dcfe41_xlsx_m3_hyperlink.png` | m-3: 하이퍼링크 delete-overlap 거절 사유(문서 무변경) |
| `screenshots/r13_beta_0dcfe41_xlsx_m3_drawing.png` | m-3/m-1: 개체 시트 oneCell 앵커 내부 삽입·그림 delete-overlap 거절 사유 |
| `screenshots/r13_beta_0dcfe41_pptx_images.png` | PPTX 슬라이드 5 그림 2장 실렌더링 |
| `screenshots/r13_beta_0dcfe41_docx_d1_images.png` | DOCX D1: 중첩 텍스트상자 그림 미지원 배지 + 본문 PNG/JPEG 2장 실렌더링 |
| `screenshots/r13_beta_0dcfe41_docx_blank_a4.png` | DOCX 새 문서 빈 A4 (794×1123px 실측) |
| `screenshots/r13_beta_0dcfe41_xlsx_reopened.png` | 편집(행 삽입·키보드 입력 88·굵게)->저장->재개방 유지 |

## NOT RUN (유지)

OS 한글 IME 조합 입력, 물리 모바일, MS Office/LibreOffice 상호운용, Desktop GUI/설치 패키지 실행, 최종 PO UAT/정식 릴리스(미승인), 성능 기준선 미측정.
