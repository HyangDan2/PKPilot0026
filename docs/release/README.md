# docs/release — 릴리스 문서 (R1.0 RC)

**소유: Pickle A(엔진) · Pickle B(통합)** — 파일 단위로 소유자가 다르다. 같은 파일을 고칠 때는 PR에서 먼저 알린다.

| 문서 | 내용 | 생성 방식 |
| --- | --- | --- |
| [`ENGINE_API.md`](./ENGINE_API.md) | 엔진 사용 설명서 — 생명주기·봉투·오류·트랜잭션·런타임 어댑터·CLI | 손으로 관리 |
| [`CAPABILITY_MATRIX.md`](./CAPABILITY_MATRIX.md) | 77함수 표 + 능력·미지원·오류 계약·런타임·적합성 | **생성물** |
| [`OSS_LICENSE_REPORT.md`](./OSS_LICENSE_REPORT.md) | 런타임 의존성 라이선스 판정(웹/Node 채널 분리) | **생성물** |
| [`RELEASE_MANIFEST.json`](./RELEASE_MANIFEST.json) | 릴리스 매니페스트 — 계약·함수 digest·게이트 판정·문서 해시·SHA | **생성물** |
| [`ENGINE_CLOSURE_REPORT.md`](./ENGINE_CLOSURE_REPORT.md) | Engine Closure 판정(G01~G15)·남은 항목·PO UAT 인계 | 손으로 관리 |
| [`PO_UAT_HANDOFF.md`](./PO_UAT_HANDOFF.md) | PO UAT 인계서 — 설치본·해시·3형식·미저장 3경로·기록 양식 | **후보·설치본 §2는 생성물**(`candidate:begin/end` 블록) · 나머지는 손으로 관리 |

## 생성물 다시 만들기

```bash
npx tsx docs/engineering-a/wo-0006/tools/build-release-docs.ts     # 인벤토리·CAPABILITY_MATRIX·RELEASE_MANIFEST·인계서 후보 블록
node docs/engineering-a/wo-0006/tools/oss-license-report.mjs        # OSS_LICENSE_REPORT
npx tsx docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts    # G04 증빙
node docs/engineering-a/wo-0006/tools/run-c09-evidence.mjs --audit origin/beta   # C09 원문(명령·exit code·stdout·SHA)
node docs/engineering-a/wo-0006/tools/run-release-qa.mjs            # 전체 회귀 증빙(로컬)
```

후보·설치본의 **유일한 출처**는 `docs/engineering-a/wo-0006/evidence/release-candidate.json`이다.
매니페스트 `candidate{}`·`desktop.packaging{}`과 인계서 §2 블록이 여기서 파생되고, 검증기 C10이 어긋남을 잡는다.
GUI 증빙(`docs/engineering-b/wo-0005/evidence/desktop-gui.json`)은 존재가 아니라 내용으로 판정한다(C11, `gui-evidence.mjs`).
출시 대상은 **Windows x64와 macOS arm64 둘 다**다 — 한쪽만 있거나 같은 OS가 두 번 오면 전역 PASS(G10)가 되지 않는다.

생성물을 손으로 고치면 `tests/core/gate-a6.test.ts`의 G14 검사가 깨진다(매니페스트 해시·수치 대조).

## 현재 배포 채널

| 채널 | 주소 | 브랜치 |
| --- | --- | --- |
| GitHub Pages (워크벤치) | https://hyangdan2.github.io/PKPilot0026/ | `beta` |
| npm 패키지 | 아직 배포하지 않음(모든 워크스페이스 `private: true`) | — |
| 데스크톱(Tauri) | 번들 빌드 완료(run #48943666310) — 실기 검증은 G10(PENDING_B), PO UAT | — |

정식 R1.0 릴리스(`main` 병합·태그·Release 발행)는 **PO 승인 이후**에만 한다.
매니페스트의 `releaseReady`는 게이트가 전부 PASS이고 GUI 실행 증빙이 있을 때만 `true`가 된다 — 현재는 `false`.
