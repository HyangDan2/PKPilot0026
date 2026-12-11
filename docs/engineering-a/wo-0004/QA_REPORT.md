# WO-0004A — QA REPORT

**PKPilot0026 — Office Standalone** · Pickle A
작성 2026-12-12 · 브랜치 `feat/wo-0004-a` (기준 `origin/beta` = `a725e80`)

## 1. 실행 결과

| 항목 | 결과 |
| --- | --- |
| `npm run typecheck` | **PASS** (packages · node driver · workbench) |
| `npx tsc -p apps/cli/tsconfig.json --noEmit` | **PASS** |
| `npm test` | **430/430 PASS** (40파일) — WO-0004A 신규 **35건** |
| `npm run build` | **PASS** (workbench production build) |
| `npm run test:e2e` | **32/32 PASS** (Chromium) |
| SDK 스키마 오라클 `npm run qa:ooxml:a` | **71파일** — 70 valid · 부정 통제 1 invalid · **PASS** |
| 보존 계측 `npm run qa:preservation` | **35종** · 실패 0 · **PASS** |
| Gate A4 | **PASS** |

실행 환경: Node 22.11.0 / npm 10.9.0, Linux x64, Playwright Chromium.
`ooxml-validate@0.0.5`는 `OOXML_VALIDATE_SKIP_ATTESTATION=1`,
`DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1`로 실행(스크립트 기본값).

## 2. 신규 테스트 인벤토리 (35건)

| 영역 | 파일 | 건수 | 검증 내용 |
| --- | --- | ---: | --- |
| 픽스처 인벤토리 | `tests/core/gate-a4.test.ts` | 2 | 골든 PPTX 16·DOCX 15, 기존 문서, 비정상 9종, 인벤토리 문서 완전성 |
| SDK 증빙 | `tests/core/gate-a4.test.ts` | 1 | 71파일 결과·부정 통제 invalid·전부 passed |
| 보존 실측 | `tests/core/gate-a4.test.ts` | 5 | No-op 100%, 재열기 100%, 비대상 변경 0, 관계/콘텐츠 타입 0, 데이터·이미지·차트·임베디드·테마·스타일·폰트 손실 0, 증빙 JSON 일치 |
| 손상 문서 | `tests/core/hardening.test.ts` | 11 | 8종 결함 → 구조화 오류, 입력 불변, XXE DOCTYPE, 빈/1바이트 입력 |
| ZIP 한도 | `tests/core/hardening.test.ts` | 4 | ZIP Bomb 전개 전 `LIMIT_EXCEEDED`(선언 8MB 근거), 기본 한도 통과, 중앙 디렉터리 해석, 파트 수 한도 |
| XML 한도 | `tests/core/hardening.test.ts` | 3 | DOCTYPE/ENTITY, 깊이·요소·크기, 실제 문서 통과 |
| Fuzz | `tests/core/hardening.test.ts` | 2 | 변이 40종(크래시·거짓 성공·입력 변경 0), ZIP 아닌 난수 10종 |
| Rollback | `tests/core/hardening.test.ts` | 2 | 실패 명령 뒤 바이트 동일, 트랜잭션 abort 원복 |
| 위험 식별 | `tests/core/hardening.test.ts` | 3 | 매크로 보존, 전자서명 식별·보존, 외부 관계 식별 |

기존 회귀: A0~A3 395건 + B Vitest 전부 PASS. Playwright 32건 PASS.

기존 단언 변경 1건: `packages/pptx/test/integrity.test.ts`의 "암호화 컨테이너 파트는 blocked로
보고한다" → "열기 단계에서 거부한다"(계약 변경, 사유는 ENGINEERING_REPORT §6.2).

## 3. Gate A4 매트릭스

| 요구 | 방법 | 결과 |
| --- | --- | --- |
| Golden Fixture 15+15 | 골든 PPTX 16 / DOCX 15 + 기존 4 + 비정상 9 | **PASS** |
| No-op Original Byte Preservation 100% | 35종 export ↔ 원본 바이트 비교 | **35/35 PASS** |
| Supported Fixture Reopen 100% | 편집 산출물 재열기 + 구조 검증 | **35/35 PASS** |
| Unrelated Part Changes 0 | 원본/산출물 파트 SHA-256 diff | **0 PASS** |
| Relationship Errors 0 | dangling + 중복 rId + 콘텐츠 타입 누락 | **0 PASS** |
| Data Loss 0 | 파트 삭제 0 + 재열기 객체 수 동일 | **0 PASS** |
| Image Loss 0 | `*/media/*` 바이트 동일 | **0 PASS** |
| False Success 0 | 계측 실패 0 · 엔진 보고와 독립 비교 | **0 PASS** |
| OOXML Package Integrity | Open XML SDK 71파일 | **PASS** |

## 4. 보존 실측 수치

`docs/engineering-a/wo-0004/evidence/preservation-metrics.json`

| 지표 | 값 |
| --- | --- |
| 픽스처 | 35 (PPTX 18 · DOCX 17) |
| 파트 | 1,301 |
| No-op 바이트 보존 | 35/35 |
| 재열기 성공 | 35/35 |
| 비대상 파트 변경 | 0 |
| 비대상 바이트 동일률 | 100.00% |
| 관계 오류 | 0 |
| 콘텐츠 타입 오류 | 0 |
| 데이터 손실 | 0 |
| 이미지 손실 | 0 |
| 차트 손실 | 0 |
| 임베디드 손실 | 0 |
| 테마/스타일/폰트 손실 | 0 / 0 / 0 |
| False Success | 0 |

픽스처별 상세는 증빙 JSON의 `measurements[]`에 있다(파트 수, 변경 파트 목록, 그룹별 보존 수,
객체 수, 결정론적 재내보내기, 구조 통계).

## 5. SDK 검증 (Open XML SDK 3.5.1)

`docs/engineering-a/wo-0004/evidence/ooxml-validation.json`

| 구분 | 파일 수 | valid | invalid |
| --- | ---: | ---: | ---: |
| 픽스처 (기존 4 + 골든 31) | 35 | 35 | 0 |
| 편집 산출물 (텍스트 1건씩) | 35 | 35 | 0 |
| 부정 통제 (`[Content_Types].xml` 삭제) | 1 | 0 | 1 |
| **합계** | **71** | **70** | **1(의도)** |

부정 통제가 valid로 나오면 오라클이 실제로 검사하지 않는 것이므로 실패로 처리한다.

## 6. 픽스처 결함·수정 이력

| 발견 | 영향 | 처리 |
| --- | --- | --- |
| python-pptx가 음수 `c:axId`를 기록(차트 4종) | SDK schema invalid | 생성기에서 절대값 정규화(WO-0002A 규칙 재사용) — 수정 후 4종 valid |
| 각주 참조가 있는 문단을 통째 교체하면 각주 연결 소실 | **데이터 손실** | `hasRichContent` 확장으로 편집 거부 — 계측 12→11 객체 감소가 재현 증거 |
| 암호화 스텁이 "열기 성공 + blocked 보고" | False Success 위험 | 열기 거부(`UNSUPPORTED_FEATURE`)로 계약 변경 |

## 7. 재현 명령

```bash
npm run fixtures:golden     # 픽스처 31 + 비정상 9 재생성 (python3 필요)
npm run qa:preservation     # 보존 계측 → evidence/preservation-metrics.json
npm run qa:ooxml:a          # SDK 전수 검증 → evidence/ooxml-validation.json
npm test                    # 430건
npm run build && npm run test:e2e
```

## 8. 미검증 항목 (PASS로 간주하지 않음)

- Microsoft Office 실제 저장 문서·IRM/암호 문서: 저장소에 없음 → **UNVERIFIED**
- macOS/Windows Office 앱에서의 재열기: **UNVERIFIED** (PO UAT 항목)
- ZIP Bomb이 전개 크기를 거짓 선언하는 경우: 전개 후 거부(부분 방어) — 후속 과제
- ZIP64: 명시 거부(미지원)
- 전자서명 유효성 검증: 식별만
