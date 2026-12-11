# `apps/cli` — `hd2lab-office`

**소유: Pickle A**

Office Engine을 파일 시스템에서 직접 실행하는 최소 Node CLI다. 문서 연산 로직은 넣지 않고
`@pkpilot0026/pptx`의 계약 함수(`PptxDocument`)에 위임한다. Node 의존(`fs`)은 이 앱에만 있다.

```bash
npx tsx apps/cli/src/index.ts catalog
npx tsx apps/cli/src/index.ts inspect fixtures/pptx/complex-deck.pptx
npx tsx apps/cli/src/index.ts slides fixtures/pptx/complex-deck.pptx --slide 3
npx tsx apps/cli/src/index.ts find fixtures/pptx/complex-deck.pptx REPLACE_ME_RUN
npx tsx apps/cli/src/index.ts replace fixtures/pptx/complex-deck.pptx REPLACE_ME_RUN DONE --out /tmp/out.pptx
npx tsx apps/cli/src/index.ts create /tmp/new.pptx --title "새 문서"
```

- 출력은 항상 JSON 한 덩어리다(성공 `{ok:true,...}`, 실패 `{ok:false,error:{code,message}}`).
- 종료 코드: `0` 성공, `64` 사용법 오류, `65` 문서·명령 실패, `70` 내부 오류.
- `WO-0005A`에서 DOCX·XLSX·headless 스키마 내보내기로 확장한다(현재 범위는 PPTX).
