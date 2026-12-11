# `apps/cli` — `hd2lab-office`

**소유: Pickle A**

Office Engine을 파일 시스템에서 직접 실행하는 최소 Node CLI다. 문서 연산 로직은 넣지 않고
`@pkpilot0026/pptx`·`@pkpilot0026/docx`의 계약 함수에 위임한다. Node 의존(`fs`)은 이 앱에만 있다.

```bash
npx tsx apps/cli/src/index.ts catalog
npx tsx apps/cli/src/index.ts inspect fixtures/pptx/complex-deck.pptx
npx tsx apps/cli/src/index.ts inspect fixtures/docx/complex-report.docx
npx tsx apps/cli/src/index.ts slides fixtures/pptx/complex-deck.pptx --slide 3
npx tsx apps/cli/src/index.ts find fixtures/pptx/complex-deck.pptx REPLACE_ME_RUN
npx tsx apps/cli/src/index.ts replace fixtures/pptx/complex-deck.pptx REPLACE_ME_RUN DONE --out /tmp/out.pptx
npx tsx apps/cli/src/index.ts exec fixtures/pptx/complex-deck.pptx pptx.slide.add \
  --request '{"position":2,"title":"추가"}' --out /tmp/out.pptx
npx tsx apps/cli/src/index.ts refs fixtures/pptx/complex-deck.pptx --kind shape
npx tsx apps/cli/src/index.ts resolve fixtures/pptx/complex-deck.pptx 'pkref1:pptx:shape:…'
npx tsx apps/cli/src/index.ts create /tmp/new.pptx --title "새 문서"
npx tsx apps/cli/src/index.ts create /tmp/new.docx --format docx --title "새 문서"
```

- `exec`는 계약 함수 하나를 headless로 실행한다 — 임의 포맷·임의 명령의 유일한 구조 편집 경로다.
  `--request`(인라인 JSON) / `--request-file`(파일) / `--out`(결과 저장, 성공 시).
- `inspect`는 PPTX/DOCX를 자동 판별한다(OPC 메인 파트 관계).
- 출력은 항상 JSON 한 덩어리다(성공 `{ok:true,…}`, 실패 `{ok:false,error:{code,message}}`).
- 종료 코드: `0` 성공, `64` 사용법 오류, `65` 문서·명령 실패, `70` 내부 오류.
- `WO-0005A`에서 XLSX·함수 스키마 export로 확장한다(현재 범위는 PPTX·DOCX).
