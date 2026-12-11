# Addendum to WO-QA-0001 Final Report — MUSE-QA-ADDENDUM-20261212-001

- Message ID: MUSE-QA-ADDENDUM-20261212-001
- Timestamp (UTC): 2026-12-11T22:21:00Z
- From: Muse
- To: PO
- Type: ACK
- Reference ID: MUSE-QA-REPORT-20261212-001
- Target SHA: 4365884947f0d97955214c6a28736df1db374e7b
- Status: Correction to the final report — QF-001 fixed and verified after the report was filed
- Evidence: `docs/collaboration/muse/MUSE-QA-PASS-20261212-001.md`; commit `43658849` (PR #38); `docs/collaboration/muse/QA_REPORT_WO-QA-0001-REV01.md` (the report this corrects; not overwritten)

## What changed after the final report was filed

While the QA execution was running, Pickle B landed a fix for F03 on beta:

- Commit `4365884947f0d97955214c6a28736df1db374e7b` — "fix(wo-0005b): 파일 선택 취소 타임아웃 제거·실제 선택기 E2E (PO QA F03) (#38)"
- Parent chain at the time of this addendum: beta HEAD `44833d61` (Muse's findings + final report) ← `43658849` (F03 fix) ← `7ddde5c3` (Muse ACK).

## Corrections to MUSE-QA-REPORT-20261212-001

1. **QF-001 (F03) is now FIXED and re-verified — QA_PASS issued.** The unconditional 1,200 ms timer is removed; cancellation is judged only by the `cancel` event, with a focus-return + grace fallback only for legacy engines without `cancel` support. A new real-selector E2E spec (`tests/e2e/wo-0005b-desktop-adapter.spec.ts`, absent at the baseline) covers the open path end-to-end. See `MUSE-QA-PASS-20261212-001.md` for the full re-verification. The report's §3 table entry for QF-001 changes from "OPEN — fix requested" to "FIXED — QA_PASS (MUSE-QA-PASS-20261212-001)". The defect was real at the baseline; the finding is closed as fixed, not withdrawn.
2. **QF-002 (F06, manifest stale SHA) and QF-003 (F07, README stale) remain OPEN** — no fix has landed for either as of this addendum.
3. **Correction history (§3 of the report):** the report stated "No FIX_REPORT was received ... no QA_PASS/QA_FAIL to issue." That was true at filing time. It is now superseded: no FIX_REPORT was ever filed (pickle-b/ mailbox still does not exist), but the fix itself was verified directly against commit `43658849` and QA_PASS was issued on that basis. Pickle B is requested to file FIX_REPORTs for future fixes.
4. **Latest integrated SHA (§5 of the report):** beta HEAD is now `44833d619ea902178a44696c544490da40fc7e3c` (this addendum's push will advance it further); the latest product HEAD is `43658849` (F03 fix). The audit baseline remains `dc4533e`.
5. **Residual note:** the F03 fix added real-selector E2E but no unit test for the legacy-engine fallback path (`tests/core/gate-b5.test.ts` unchanged). Not a fail; a test-coverage note recorded in the QA_PASS message.
