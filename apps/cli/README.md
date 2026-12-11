# `apps/cli` — `hd2lab-office`

**소유: Pickle A**

Office Engine을 파일 시스템에서 직접 실행하는 최소 Node CLI다. 문서 연산 로직은 넣지 않고
`@pkpilot0026/pptx`·`@pkpilot0026/docx`의 계약 함수에 위임한다. Node 의존(`fs`)은 이 앱에만 있다.

```bash
npx tsx apps/cli/src/index.ts catalog
npx tsx apps/cli/src/index.ts functions --format pptx      # 함수 인벤토리(스키마 id)
npx tsx apps/cli/src/index.ts manifest --out manifest.json # 함수 스키마 export(A504)
npx tsx apps/cli/src/index.ts schema pptx.text.set --request '{"slideIndex":1}'
npx tsx apps/cli/src/index.ts tools                        # Agent/MCP 도구 74개
npx tsx apps/cli/src/index.ts inspect fixtures/pptx/complex-deck.pptx
npx tsx apps/cli/src/index.ts export fixtures/pptx/complex-deck.pptx --out /tmp/copy.pptx
npx tsx apps/cli/src/index.ts exec fixtures/pptx/complex-deck.pptx pptx.slide.add \
  --request '{"position":2,"title":"추가"}' --out /tmp/out.pptx
npx tsx apps/cli/src/index.ts create /tmp/new.docx --format docx --title "새 문서"
```

## 명령 (20)

| 명령 | 설명 |
| --- | --- |
| `catalog` | 계약 함수 카탈로그 + 오류 계약 digest + manifest digest |
| `functions [--format]` | manifest 기반 함수 인벤토리(파일 불필요) |
| `manifest [--format] [--out] [--compact]` | JSON Schema export(파일 없으면 stdout) |
| `schema <functionId> [--request JSON]` | 입력·출력 스키마 + 요청 사전 검증 |
| `tools [--format]` | Agent/MCP 도구 기술자(`tools/list` 본문) |
| `inspect <file>` | 문서 인벤토리(PPTX/DOCX 자동 판별) |
| `export <file> --out FILE` | 내보내기(변경 없으면 원본 바이트·`changed:false`) |
| `slides`·`find`·`replace`·`refs`·`resolve`·`check`·`capability`·`layout`·`chart`·`template`·`batch`·`tx`·`create` | 포맷별 구조 조회·편집·트랜잭션 |

## 출력·종료 코드

- 출력은 항상 JSON 한 덩어리다(성공 `{ok:true,…}`, 실패 `{ok:false,error:{code,message}}`).
- 종료 코드: `0` 성공, `64` 사용법 오류(`error.code: "CLI_USAGE"`), `65` 문서·명령 실패
  (엔진 `ErrorCode`), `70` 내부 오류.
- `exec`는 `requestDigest`·`valueDigest`·`document.inventoryDigest`를 함께 낸다 — 런타임
  패리티(`docs/engineering-a/wo-0005/tools/parity-harness.mjs`)와 같은 비교 기준이다.
- 큰 출력(>250KB, `tools`·`manifest`)을 자르지 않도록 `process.exit()` 대신 `process.exitCode`를 쓴다.

## 범위

PPTX·DOCX만 실행한다(XLSX 엔진은 Pickle B 소유). `manifest`/`functions`/`tools`도 같은 두
포맷의 manifest에서 생성된다.
