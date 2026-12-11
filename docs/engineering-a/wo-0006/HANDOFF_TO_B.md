# HANDOFF TO PICKLE B — WO-0006A (R1.0 RC)

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle A → Pickle B |
| 기준 (`beta`) | **`b7dd229`** (B의 WO-0003B 통합 지점) |
| 엔진 최종 SHA | **`27327f0`** (`beta`, PR #29 스쿼시 머지) |
| 계약 | **v1.0.0 (rc-frozen)** — 0.5.0 대비 비호환 변경 **0건** |
| A 소유 변경 | `packages/contracts`(동결 기록) · `packages/pptx`(배치 충돌 판정) · `packages/core`(주석) · `tests/core` · `docs/engineering-a` · `docs/release` |
| B 소유 파일 수정 | **없음** |

> **후속 기록 (2026-12-12): §3.1 G04는 종료됐다.** B가 WO-0004B에서 `packages/xlsx/src/session.ts`의
> `#writeChangedParts()`를 쓰기 전후 파트 매니페스트 diff 기반으로 바꾸어 `[Content_Types].xml` 누락을 없앴고,
> A가 `beta` `13ec086`에서 **14/14 PASS**를 확인해 `evidence/gates.json` G04를 `PASS`로 올리고
> `evidence/xlsx-contract.json`·`RELEASE_MANIFEST.json`을 재생성했다. 테스트의 "허용되는 유일한 결함"
> 예외도 걷어냈다. 남은 `PENDING_B`는 §3.2 G10 하나다. 아래 §3.1 본문은 요청 당시 기록으로 남긴다.

---

## 1. 요약 — B가 받는 것과 할 일

| 항목 | 상태 | B가 할 일 |
| --- | --- | --- |
| 계약 동결(v1.0.0) | 완료 | manifest/도구에 버전 문자열을 쓰는 곳이 있으면 1.0.0으로(타입 import는 그대로) |
| 배치 `conflictScope:'part'` | **A가 수정 완료** | 워크벤치 코드 변경 불필요 — §2 참고 |
| XLSX `changedParts` 누락 (G04) | **B 수정 필요** | §3.1 — 위치·수정안 확정 |
| Desktop WebView (G10) | PENDING_B | §3.2 — 실행 증거 1건 |
| 릴리스 문서 공유 | 완료 | §3.3 — `docs/release` 충돌 방지 규칙 |
| XLSX 트랜잭션 | R1.0 범위 밖 | §2.3 — B 스냅샷 히스토리 유지 |

---

## 2. B의 `HANDOFF_TO_A.md`(WO-0003B) §2에 대한 회신 — `conflictScope`

### 2.1 결론

1. **기본값은 `'object'`로 확정한다.** 이미 그렇게 동작한다: 요청 스키마는 `operations`만 필수이고
   (`packages/pptx/src/schemas.ts`), 엔진은 `request.conflictScope ?? 'object'`다. B가 명시적으로
   `'object'`를 보내는 현재 방식은 그대로 두면 된다. R1.0 RC 계약은 필드를 유지한다(동결 중
   필수 필드를 선택으로 바꾸지 않는다 — 스키마·엔진 동작은 이미 선택적이다).
2. **`'part'`에서 정상 `slide.add` 2건이 막히던 결함은 A가 고쳤다.** B 쪽 변경은 필요 없다.

### 2.2 판정 기준 (계약에 반영한 문장)

> `conflictScope:'part'`는 두 명령이 **같은 기존 파트의 상태**를 건드릴 때 `BATCH_CONFLICT`다.
> 새 파트를 만드는 **append-only 생성 연산**(`pptx.slide.add`·`pptx.slide.duplicate`)은 기존 파트를
> 대상으로 하지 않으므로 충돌 키를 갖지 않는다. 두 장 추가는 순서가 바뀌어도 결과가 같고,
> 다른 명령의 인덱스 주소를 무효화하지 않는다. 반면 **삭제·이동**은 기존 인덱스를 밀어내므로
> 파트 충돌로 남는다.

- `packages/pptx/src/document.ts` `batchKeys()` — `part` 범위에서 `slide.add`·`slide.duplicate`는
  빈 키 집합을 돌려준다(이전에는 `part:ppt/presentation.xml`를 공유해 충돌).
- `packages/core/src/batch.ts`·`packages/contracts/src/result.ts` — 같은 판정과 `results` 순서 보장을 주석으로 고정.

### 2.3 검증 (A 테스트로 확인된 동작)

| 시나리오 | 결과 |
| --- | --- |
| `part` + `slide.add` ×2 | **커밋** (5장 → 7장), `changedParts`에 `ppt/presentation.xml` |
| `part` + `slide.delete(1)` ×2 | **BATCH_CONFLICT**, 문서 무변경 |
| `conflictScope` 생략 | `'object'`로 동작, `results[i]` = `operations[i]` |
| `object` + 서로 다른 슬라이드의 `text.set` ×2 | 커밋 (같은 슬라이드면 객체 충돌) |

남은 한계(문서화): 인덱스가 밀리는 조합(`slide.delete` + 다른 슬라이드 인덱스 편집)은 `'object'`
범위에서도 충돌로 잡히지 않는다. 이런 배치는 `expectedRevision`을 함께 보내거나 한 번에 하나씩
실행하는 편이 안전하다 — UI 안내 문구에 넣을 만하다.

### 2.4 `results` 순서

`BatchResult.results[i]`는 보낸 `operations[i]`의 결과다(충돌·건너뜀 경로 포함). 계약 주석에
명시했으니 B의 "순서로 매핑" 가정은 그대로 유효하다.

### 2.5 XLSX 트랜잭션

R1.0 RC에서 A가 XLSX 트랜잭션을 추가하지 않는다(범위 밖). B의 스냅샷 히스토리(깊이 100)를 유지한다.
R2.0 후보로만 남긴다.

---

## 3. B가 할 일

### 3.1 [필수 → **종료**] G04 — XLSX `changedParts`에서 `[Content_Types].xml` 누락

**현상**: `xl/sharedStrings.xml`이 없던 워크북에 처음 셀을 쓰면 엔진이 sharedStrings 파트를 만들고
`[Content_Types].xml`에 Override를 추가하지만, 성공 응답 `meta.changedParts`에는 두 파트만 들어간다.

**계약 위반**: `changedParts` 밖 파트는 입력과 바이트 동일이어야 한다(CC-03). 실제로는 `[Content_Types].xml`이
바뀌었다.

**재현**:
```bash
npx tsx docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts
# G04 XLSX 계약 호환성: 13/14 PASS → FAIL
#   FAIL XC-07 … 누락=[[Content_Types].xml]
```

**원인(추정)**: `packages/xlsx/src/session.ts` `#writeChangedParts()`에서 새 파트를 만들 때
`this.#pkg.setPart(name, entry.data, contentType)`가 콘텐츠 타입을 갱신하지만, `changed` 배열에는
`name`만 push한다.

**수정안(둘 중 하나)**:
1. 쓰기 루프가 끝난 뒤 `this.#store.diffSinceOpen()`의 `added`·`changed`를 합쳐 반환한다
   (다른 경로의 누락도 함께 막힌다 — 권장).
2. `setPart`가 콘텐츠 타입을 바꿨는지 반환값/`ensureContentType` 결과로 받아
   `if (contentTypeChanged) changed.push('[Content_Types].xml')`.

**부수 관찰(비차단)**: 같은 값을 두 번 쓰면 바이트는 같지만 `changedParts`가 4개로 늘어난다(과다 보고).
`diffSinceOpen()` 기준으로 바꾸면 함께 정리된다.

**확인**: 위 명령이 `14/14 PASS`가 되면 `tests/core/gate-a6.test.ts`의 G04 서명 단언이 자동으로 통과한다.

### 3.2 [필수] G10 — Desktop WebView 실행 증거

엔진 번들은 런타임을 분기하지 않는다. B가 `apps/desktop`에서 아래를 실행하고 결과를
`docs/engineering-b/**`에 남겨 주면 G10을 PASS로 바꾼다.

1. Workbench 번들을 WebView에 올린 뒤 `docs/engineering-a/wo-0005/HANDOFF_TO_B.md` §3의 4시나리오를 실행.
2. export 바이트 sha256이 Node 실행과 같은지 비교(패리티 하네스 `--runtimes tauri-webview`).
3. 맥(WebKit)/윈도(WebView2) 각 1회.

### 3.3 `docs/release` 공유 규칙

- A가 만든 5종: `ENGINE_API.md` · `CAPABILITY_MATRIX.md` · `OSS_LICENSE_REPORT.md` ·
  `ENGINE_CLOSURE_REPORT.md` · `RELEASE_MANIFEST.json`.
- `CAPABILITY_MATRIX.md`·`RELEASE_MANIFEST.json`은 **생성기 산출물**이다. 손으로 고치면
  `tests/core/gate-a6.test.ts`가 깨진다. 바꿀 것이 있으면
  `npx tsx docs/engineering-a/wo-0006/tools/build-release-docs.ts`를 다시 돌린다.
- B가 릴리스 노트·SBOM을 같은 디렉터리에 추가하는 것은 환영. 같은 파일을 고칠 때는 PR에서 먼저 알려 달라.

### 3.4 XLSX 라이선스 정리 항목

웹 배포물은 100% 퍼미시브다(차단 0). 다만 Node 전용 `exceljs` 경로에 `buffers@0.1.1`(라이선스 미확인,
업스트림 404)이 있다. Desktop/CLI에 ExcelJS 코덱을 싣기 전에 `unzipper` 의존을 걷어내거나 대체하라.
상세: `docs/release/OSS_LICENSE_REPORT.md` §3.

### 3.5 계약 동결 이후

- `CONTRACT_VERSION` = `1.0.0`. 공개 함수 시그니처·입출력 스키마·오류 코드 의미·리비전 형식·
  RuntimeAdapter는 동결됐다(`packages/contracts/src/freeze.ts`).
- 결함 교정 외 변경이 필요하면 PO 승인 대상이다. B가 공용 계약에 필요한 것이 있으면
  이 문서에 이어 적어 달라 — A가 구현한다.

---

## 4. 인수 체크리스트

```bash
# 1) 계약·함수 인벤토리
npx tsx docs/engineering-a/wo-0006/tools/build-release-docs.ts
git diff --exit-code docs/release/CAPABILITY_MATRIX.md docs/release/RELEASE_MANIFEST.json  # 생성물이 최신인지

# 2) G04 (B 결함 확인)
npx tsx docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts

# 3) 전체 회귀
node docs/engineering-a/wo-0006/tools/run-release-qa.mjs
```

| 확인 | 기대 |
| --- | --- |
| `npm test` | 498/498 (gate-a6 포함) → **527/527**(B 추가분) |
| E2E | 48/48 → **108/108** |
| G04 | ~~현재 13/14~~ → **14/14 PASS** (B 수정 반영, 2026-12-12) |
| `RELEASE_MANIFEST.json` `gates[]` | G04 `PASS`로 재생성 완료 (남은 `PENDING_B`는 G10) |
| `source.betaHead` | 스쿼시 머지 SHA로 갱신 |

---

## 5. A가 B에게 요청하는 확인

1. §2.2 판정 기준(append-only 생성 연산 예외)으로 워크벤치 배치 탭이 **`'object'`를 계속 보내도**
   문제가 없는지 — A 테스트로는 문제없음.
2. §3.1 수정 후 `changedParts`가 과다 보고되던 두 번째 호출도 함께 정리되는지.
3. Desktop WebView 증거(G10)를 어느 브랜치/문서에 남길지.
