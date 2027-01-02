# REV01 Gate HOLD 교정 — Pickle A (P1-2 · P1-3 동시성)

- **대상**: `HyangDan2/PKPilot0026#86` REV01(`#issuecomment-8030693799`) P1-2 동시 생성 덮어쓰기 · P1-3 동시 저장 수정 유실
- **base**: PR #89 exact `6afac6e03105ddbb83f445f30e548f06551117b6` (`feat/r20-agent-integration`)
- **브랜치**: `feat/r20-fix-a-concurrency`
- **범위**: `packages/office-mcp-module` (문서 세션 관리자) — 도구 124·manifest·권한·공용 엔진·`errors.ts` 오류 표 무변경
- **비고**: P1-1(실제 Desktop `__PKPILOT_MCP_HOST__` 호스트 브리지)은 Pickle B(`feat/r20-fix-b-native-host`)가 병렬 담당

## 1. 원인

- **P1-2** `OfficeDocumentManager.create`: `resolve().exists` 검사 뒤 임시 파일을 쓰고 `rename(temp, target)`으로 commit했다.
  `rename`은 POSIX에서 기존 파일을 덮어쓰므로, 두 세션이 같은 신규 경로를 동시에 생성하면 **둘 다 성공**하고
  디스크에는 마지막 rename 파일 하나만 남았다.
- **P1-3** `OfficeDocumentManager.save`: `expectedRevision` 확인 → 디스크 `sha256 === savedDigest` 확인 →
  `export()` → 임시 파일 → `rename` 사이에 직렬화가 없었다. 같은 파일을 연 두 세션이 각각 편집해 동시에 저장하면
  둘 다 digest 검사를 통과해 **둘 다 성공**하고 마지막 rename만 남아 먼저 저장된 수정이 유실됐다.

## 2. 교정

- 신규 `packages/office-mcp-module/src/path-lock.ts`
  - **canonical 락 키**: 존재하는 파일 `realpath`, 새 파일 `realpath(부모)+이름`, macOS/Windows는 소문자 정규화(대소문자 비구분 FS).
  - **2중 직렬화**: 프로세스 내 FIFO 뮤텍스(모듈 인스턴스·세션 무관 전역 키) + 프로세스 간 advisory lockfile
    (`O_CREAT|O_EXCL`, OS 임시 디렉터리 `pkpilot0026-office-mcp-locks/`). 소유 pid 사망·장기 경과(120s) stale 락은
    원자적 rename 격리 후 내용 대조로 회수, 살아 있는 남의 락은 가로채지 않고 대기(상한 30s → `LOCK_TIMEOUT`).
- `packages/office-mcp-module/src/documents.ts`
  - **create**: 락 안에서 `workspaces.resolve` 재검사(선점·symlink) → 임시 파일 `wx` 쓰기 + `fsync` →
    `link(temp, target)`(대상이 있으면 커널 `EEXIST`) → 디렉터리 fsync(best effort). 하드링크 미지원 FS는
    `open(target,'wx')` 직접 쓰기 + 실패 시 방금 만든 파일만 정리. 패자는 `FILE_EXISTS`(`isError:true`,
    `recoverable:true`, `documentUnchanged:true`), 선행/기존 파일 바이트 보존, 패자 세션에 문서 미등록.
  - **save**: 락 안에서 세션 바인딩·`expectedRevision` 재확인 → 실제 경로 재검사 → 디스크 `sha256` vs `savedDigest`
    → `export()` → 임시 파일 쓰기·`fsync` → `rename` → `savedDigest`/`savedRevision` 갱신을 한 임계 구역으로 묶음.
    후행 저장은 `EXTERNAL_MODIFICATION`(`details.documentId/expectedDigest/actualDigest`, `recoverable:false`,
    `documentUnchanged:true`), 리비전 불일치는 `STALE_REVISION`. 실패 세션은 `dirty:true`·revision 불변.
  - 공개 export 시그니처(`createOfficeMcpModule`·`OfficeDocumentManager` 등)와 오류 코드 정의 변경 없음.
- 계약 문서 갱신: `CONTRACT.md §3.4.1`, E2E 실행기에 HTTP 두 세션 동시성 검사 5건 추가(`tools/mcp-e2e.ts`),
  `evidence/mcp-e2e-evidence.json` 재생성.

## 3. 수정 전 FAIL → 수정 후 PASS

| 시점 | 명령 | 결과 |
| --- | --- | --- |
| base `6afac6e` | `npx vitest run packages/office-mcp-module/test/office-mcp-concurrency.test.ts` (당시 13건) | **8 failed / 5 passed** — 동시 create(XLSX·PPTX·DOCX·2 모듈 인스턴스·반복 5회)와 동시 save(XLSX·PPTX·DOCX)에서 양쪽 모두 성공 |
| 수정 후 | 위 파일 + path-lock 4건 = 17건 | **17 passed** |
| 수정 후 | `MCPILOT_DIR=… npx vitest run packages/office-mcp-module/test` | **35 passed** (기존 17 + compat 1 + 동시성 17) |
| 수정 후 | `MCPILOT_DIR=… npm test` (전체) | **103 files / 1158 tests passed** |
| 수정 후 | `npm run typecheck` | PASS |
| 수정 후 | `MCPILOT_DIR=… npx tsx docs/engineering-a/wo-r20-a/tools/mcp-e2e.ts` | **55/55 PASS** (기존 50 + HTTP 두 세션 동시성 5) |

동시성 테스트(`test/office-mcp-concurrency.test.ts`, 17건):
1. P1-2 XLSX·PPTX·DOCX·모듈 2인스턴스·반복 5회: 정확히 1개 성공, 패자 `FILE_EXISTS`(recoverable/documentUnchanged), 디스크는 성공 digest, 임시 파일 잔존 없음.
2. 기존 파일 create는 `FILE_EXISTS`(덮어쓰기 금지 유지).
3. P1-3 XLSX·PPTX·DOCX: 두 세션 각각 편집 후 동시 save → 성공 1 · `EXTERNAL_MODIFICATION` 1, 후행 `actualDigest ===` 성공 sha,
   디스크·재개방 값은 먼저 저장된 수정본, 후행 세션 `dirty:true`·revision 불변.
4. 실패 저장은 디스크 원본을 한 바이트도 바꾸지 않음 / 같은 세션 중복 동시 save는 같은 sha(noOp) / 리비전 불일치 `STALE_REVISION` /
   외부 변경 후 동시 save는 둘 다 `EXTERNAL_MODIFICATION` + 외부 원본 보존.
5. 경로 락: in-process FIFO 직렬화, 죽은 pid stale lockfile 회수, 살아 있는 남의 락은 가로채지 않고 `LOCK_TIMEOUT`,
   실제 자식 프로세스가 잡은 락을 기다렸다가 획득(프로세스 간 lockfile).

## 4. 해시

- 도구 목록 다이제스트(`officeToolListJson().digest`): `3e1a1373ac237578fe9afdb515e6fe841f132dab6703ec83ff613d2397ed108a` (124 = 엔진 118 + 생명주기 6, 불변)
- 패키지 소스 sha256(`packages/office-mcp-module` `src/*.ts` 9 + `package.json` + `tsconfig.json` = 11파일, 정렬 경로+파일 sha256 결합):
  `0b14e139040cff099dad5b1825871839dfbcd571ce8de0def85fa6c93e56c7ce`
  - `src/documents.ts` `cd1e713ca7c04ae7eb5e94b4be8ddc1209e68ad3ce88cfc3de64801dc0b915de`
  - `src/path-lock.ts` `43e658743a53418ea501bf4ede6145992c9cce212254ff55ef265d31ef7366a8`
  - `src/workspace.ts` `1df52fc626f8dfb80ba3fe9d39e1ef0418e5a22a3cd02d4f553da0c9340eb5e4` (무변경)
- 이전 A 보고의 패키지 소스 해시(`70cbdc80…`, 당시 10파일)는 `path-lock.ts` 추가·`documents.ts` 수정으로 달라졌다(의도된 변경).

## 5. Known limitations / NOT RUN

- **Windows 실기**: 미실행(Linux 컨테이너). 하드링크 미지원 FS fallback과 디렉터리 fsync 생략 경로는 코드에 있으나 실기 검증은 NOT RUN.
- **NFS/SMB 등 원격 FS**: POSIX `link`/`rename` 원자성에 의존. advisory lockfile은 로컬 `os.tmpdir()` 기준(다중 호스트 공유 FS는 범위 외).
- **Workbench 충돌 배너·재확인 UI**: A 모듈은 구조화 오류 코드(`FILE_EXISTS`·`EXTERNAL_MODIFICATION`·`STALE_REVISION`)로 계약을 제공하고,
  host/UI 연결은 Pickle B(P1-1) 통합 범위다.
- 실제 소비자 레포(`HDAI/HD2AI`·`CHAI/CH2AI`) 실연결·Release·`main`/`beta` 병합은 범위 외(NOT RUN).
