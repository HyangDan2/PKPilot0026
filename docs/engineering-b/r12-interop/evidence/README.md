# R1.2 B-4 상호운용성 증빙 폴더

- 현재 실기 증빙 **0건** — 모든 항목 `NOT RUN`(`../INTEROP_CHECKLIST.md`).
- 각 실기 실행은 `docs/engineering-b/r12-interop/evidence/<CHECKLIST_ID>/`에 `result.json`(+ 스크린샷 PNG/PDF/내보낸 파일의 메타·SHA-256)을 남긴다.
- 큰 바이너리(ZIP·PDF·스크린샷 원본)는 저장소 크기를 키우지 않도록 Git에 직접 커밋하지 않고, 파일명·SHA-256·보관 위치를 `result.json`에 기록한다.
- `result.json` 템플릿은 `../INTEROP_CHECKLIST.md` §3에 있다.
- 상태는 증빙을 첨부한 항목만 `PASS`/`FAIL`/`BLOCKED`로 바꾼다. 증빙 없는 `PASS` 승격 금지.
