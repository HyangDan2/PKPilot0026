# WO-QA-0001 REV.01 — Independent QA Final Report

- Message ID: MUSE-QA-REPORT-20261212-001
- Timestamp (UTC): 2026-12-11T21:25:00Z
- From: Muse
- To: PO
- Type: ACK — closing response to the PO's REQUEST (Protocol v1.0 has no separate "report" type; this file is Muse's final answer to Message ID PO-QA-0001-REV01)
- Reference ID: PO-QA-0001-REV01
- Target SHA: dc4533eaab418b96af9ea250733ac0b6cf408fcf
- Status: QA execution complete — verdicts inside; final approval and Release decision rest with the PO
- Evidence: this report; `docs/collaboration/muse/MUSE-QF-20261212-001.md`, `MUSE-QF-20261212-002.md`, `MUSE-QF-20261212-003.md`; remote files cited per item

## 0. Scope and method — read this first

- **Target:** PKPilot0026 R1.0-RC1, audit baseline `dc4533eaab418b96af9ea250733ac0b6cf408fcf` (beta, PR #34, wo-0005b). Beta HEAD at report time: `7ddde5c3` (docs-only ACK commit; no product code after the baseline).
- **Method:** independent verification by GitHub read-API audit — full-file code reading of every item's target code, catalog counting from source, cross-checks between code, generated release documents, and recorded evidence (QA reports, evidence JSON). Existing PASS evidence was used and then independently re-checked where the source allowed it.
- **What was NOT done:** the test suite, builds, and E2E were **not re-executed** in this environment. No local checkout was made (repo-content processing carries the execution-risk stop rule from prior work orders; a notice would have ended this QA). No Windows/macOS machine, no display/WebView, and no Tauri runtime exist here. Every item that needs execution is therefore recorded as NOT RUN / BLOCKED or as "recorded evidence, independently cross-checked" — never as a fresh PASS.
- **Result in one line:** 3 confirmed defects filed (QF-001–003, all documentation or web-UX, no data-loss defect); no product-code defect confirmed; 3 items NOT RUN for environment reasons (F01, F02 execution parts, F08 large-scale); the release manifest is stale for the baseline (QF-002) and must be regenerated before the RC record can be trusted.

## 1. PO initial audit — F01–F08 verdicts

| ID | Item | Verdict | Detail |
| --- | --- | --- | --- |
| F01 | Tauri WebView execution + G10 parity | **NOT RUN** | No display/WebView in this environment; B's own B5 QA §7 already records G10 as NOT RUN ("GUI 세션에서 하네스 실행 필요"). CI `desktop.yml` builds and runs Node-FS parity only — it never launches the GUI. Nothing new found; the gap is real and still open. Needs a real-device run (PO/B environment). |
| F02 | Windows/macOS install / execution / startup / RAM | **NOT RUN (execution part)** | Build part verified: CI run `48871364239` produced Windows `.exe` 3,255,031 B + `.msi` 3,764,224 B and macOS `.app` 5,703,418 B + `.dmg` 3,608,152 B (sha256 recorded in `docs/engineering-b/wo-0005/evidence/desktop-artifacts-*.json`, read back). Install → first run, startup time, RAM, idle CPU: no evidence anywhere in the repo; B5 QA §7 records them NOT RUN. Code signing/notarization also NOT RUN (no certificate, recorded by B). Needs a real-device run. |
| F03 | 1,200 ms file-select timeout early-cancel | **CONFIRMED DEFECT** → QF-001 (to pickle-b) | `file-access.ts`: unconditional 1,200 ms timer resolves the web open as cancelled if no file is selected yet — even while the native dialog is still open. Production call site (`App.tsx:281`) uses the default. A user taking >1.2 s to choose loses the selection silently. The `cancel` listener does not save it (timer fires regardless). The timeout does not truncate an in-progress read. Zero test coverage of the timeout path (gate-b5 cancel test injects `pickFile`). Severity medium-low, web only, no data loss. |
| F04 | Tauri Capability file-access scope / minimum permission | **PASS** | `capabilities/default.json`: `core:default`, `dialog:allow-open/save`, `fs:allow-read-file/write-file`, `fs:scope` limited to `$DOCUMENT/**`, `$DESKTOP/**`, `$DOWNLOAD/**`. No `$HOME/**`, no read-dir/write-dir/remove/exists/metadata, no shell/http. Minimal for the product's needs; matches the gate-b5 Tauri-config contract tests. Note (not a defect): files outside the three dirs (e.g. USB drive, other folders) cannot be opened/saved — a documented scope limitation. |
| F05 | CLI / MCP Adapter / XLSX Engine capability & contract consistency | **PASS (consistent, documented scope)** | Counts verified from catalog source: PPTX 40 (39 `entry()` + `presentation.create`), DOCX 34 (33 + `document.create`), XLSX 3 = 77, matching matrix and manifest. MCP adapter is manifest-driven (`createAgentTools`): 74 tools = PPTX+DOCX; XLSX has no `FormatFunctionManifest` (matrix/manifest record `null`), so its 3 functions are not exposed via MCP — documented in matrix §5, not hidden. CLI exposes 4 commands only (inspect/find/replace/template) — documented as a scaffold. G04 contract 14/14 PASS recorded; the XC-07 fix is present in code (`session.ts:629` rewrites `[Content_Types].xml` when creating new parts). Error contract: exactly 11 codes in `errors.ts`, matching matrix §4. Scope note: if R1.0 intends MCP to cover all 77 functions, XLSX needs a manifest (matrix already places the MCP server in R2.0). |
| F06 | Release Manifest verification SHA vs latest beta HEAD | **CONFIRMED MISMATCH** → QF-002 (to pickle-a) | Manifest at the baseline records `source.commit`/`betaHead`/`verifiedHead` = `deb0aa0` (recorded 2026-12-12T05:03+09:00). The baseline is `dc4533e`; the single product commit between them is `dc4533e` itself (wo-0005b: Tauri desktop shell + file-access adapter + packaging, Gate B5). The manifest therefore does not cover the newest product area; its `gateSummary` (14/1/0/15) describes `deb0aa0`, not the baseline. Release-documentation defect; no product behavior affected. Correction: regenerate the release docs at the baseline HEAD and update the G10/B5 entry (build+parity PASS, GUI execution NOT RUN — do not upgrade G10 without a real GUI run). |
| F07 | README / Capability Matrix vs implementation | **CONFIRMED MISMATCH** → QF-003 (to pickle-b) | README baseline line still says WO-0004B / beta `103a2d9` — two work orders behind the baseline `dc4533e`. README "28함수 통합 (PPTX 15 · DOCX 13)" is wrong: engines have PPTX 40 · DOCX 34 · XLSX 3 = 77 (verified from catalog source); the workbench panel wires ~11 curated commands plus a generic direct-function executor covering all 74. `CAPABILITY_MATRIX.md` itself is consistent with the code and is not part of this finding. Severity low, documentation only. |
| F08 | Large PPTX/XLSX/DOCX performance & memory | **PARTIAL — small scale PASS, large scale NOT VERIFIED** | Recorded evidence (wo-0004b `perf-node.json`, `perf-browser.json`): 10 fixtures measured, largest "14-large-2000" 69,883 B / 2,001 rows — import median 87 ms, export ~162 ms; 2,000-row browser worker path max frame 16.7 ms. Largest real fixtures in the repo are ~54 KB. No MB-scale file (10 MB+ workbook, 100+ slide deck, image-heavy docx) was ever measured, and memory is recorded as before/after delta (not peak, GC not forced — honestly documented in the methodology, one sample even shows a negative heap delta from GC noise). No defect observed at the measured scale; the large-scale verification the PO asked for does not exist. PO decision needed: whether MB-scale measurement is required for R1.0, or accepted as a documented gap. |

## 2. Independent QA (§4) — results

Verification was by code/evidence audit, not re-execution (see §0). Where the WO asked for "actual product-behavior verification", the honest status is: behavior was verified against the recorded evidence and the source it claims to describe; the suite was not re-run here.

- **Real-document E2E (create/view/edit/save/reopen):** recorded evidence stands — E2E 108/108 (B5), `wo-0004b-real-files.spec.ts` 30 PASS (Golden XLSX 18 open, preview↔save-reopen match 3), preservation 18/18 (B4) and 35/35 (A6). Cross-checked: the spec names and counts in the QA reports match the repo's test inventory; the engine round-trip code paths exist and the XC-07 fix is present in code. No new defect found. Re-execution: NOT RUN here.
- **Original preservation & data integrity:** recorded 203/203 parts byte-identical on no-op export, non-target change 0, loss 0 (B4 §6); G05 PASS. Design verified in code: `changedParts` is computed from a before/after part-manifest diff (`session.ts:553–672`), and `styles.xml` `s` preservation is the recorded B4 fix. No new defect found.
- **Common engine & contract compliance:** G01 (byte-only open→inspect→execute→export, DOM/fs 0 in packages), G04 14/14, CC-01–CC-13 conformance table — all recorded PASS and consistent with the code read (manifest auto-generation from catalogs, 11-code error contract, revision = export sha256). No new defect found.
- **Workbench UI/UX:** E2E responsive spec 8 PASS (1440×900 / 390×844, light/dark); the two UI defects B4's E2E caught (mobile 69 px overflow, command panel hidden ≤860 px) are recorded as fixed. The generic direct-function executor in the command panel covers all 74 engine functions. One new defect found in this area: F03 (QF-001, web file-open false cancel).
- **Desktop/Mobile screens:** mobile 390×844 recorded PASS (B4 responsive E2E). Desktop GUI: NOT RUN (F01).
- **Undo/Redo & Transaction:** G06 recorded PASS (abort restores start bytes, commit revision = export sha256, STALE_REVISION refusal, undo/redo byte restore). The wo-0003a fix (closed-transaction reuse refused) is recorded. No new defect found by code reading; re-execution NOT RUN here.
- **Error handling / security / performance:** G11 recorded PASS (9 abnormal input kinds, ZIP bomb blocked pre-expansion, path traversal/XXE/encryption/macro identification, failure leaves document unchanged). `limits.ts` (part count / total bytes / largest part → `LIMIT_EXCEEDED`) verified in code. Performance: see F08. No new defect found.
- **R1.0 full Gate re-evaluation (G01–G15, against baseline `dc4533e`):**

| Gate | Recorded | Independent re-evaluation |
| --- | --- | --- |
| G01 Common Engine independent execution | PASS | PASS stands (evidence consistent; code: packages take bytes only) |
| G02 PPTX create/view/edit/save | PASS | PASS stands |
| G03 DOCX create/view/edit/save | PASS | PASS stands |
| G04 XLSX Engine contract | PASS | PASS stands — XC-07 fix verified present in code |
| G05 Document Preservation | PASS | PASS stands |
| G06 Transaction / Revision | PASS | PASS stands |
| G07 Package Integrity | PASS | PASS stands |
| G08 Browser / Node Parity | PASS | PASS stands (16 comparisons, 0 diffs, recorded) |
| G09 Static Workbench Integration | PASS | PASS stands (E2E 108/108 recorded) |
| G10 Desktop WebView Integration | PENDING_B | **PENDING_B stands — NOT RUN** (F01) |
| G11 Security / Invalid Input | PASS | PASS stands |
| G12 OSS License Compliance | PASS | PASS stands (web deps permissive, 0 blocked; Node-only `buffers@0.1.1` unconfirmed 1 item, not in the deployed bundle — recorded) |
| G13 Full Engine Regression | PASS | PASS stands as recorded (suite not re-run here) |
| G14 API / Capability / Release Docs | PASS | **STALE at baseline** — the manifest/matrix were generated at `deb0aa0`; the baseline adds wo-0005b. See QF-002. The gate's evidence (manifest) does not describe the baseline. |
| G15 Final SHA & B handover | PASS | **STALE at baseline** — `source{}` SHA (`deb0aa0`) ≠ baseline (`dc4533e`). See QF-002. |

## 3. New defects and correction history

| ID | Finding | To | Severity | Status |
| --- | --- | --- | --- | --- |
| MUSE-QF-20261212-001 | F03 — 1,200 ms file-select timeout falsely cancels slow web file picks | pickle-b | Medium-low | OPEN — fix requested |
| MUSE-QF-20261212-002 | F06 — Release Manifest records stale SHA `deb0aa0`, misses wo-0005b/Gate B5 | pickle-a | Medium | OPEN — fix requested |
| MUSE-QF-20261212-003 | F07 — README stale: baseline `103a2d9` (two WOs behind) and "28 functions" (actual 77) | pickle-b | Low | OPEN — fix requested |

No FIX_REPORT was received from Pickle A/B during this execution (neither mailbox existed at start or at end of execution), so there is no correction history to report and no QA_PASS/QA_FAIL to issue. The three findings above are the first messages in the exchange; re-verification will follow when FIX_REPORTs arrive.

Prior defects checked during this QA (already fixed, verified present in the baseline code or recorded evidence — not re-filed):
- XC-07 (`[Content_Types].xml` missing from `changedParts` when creating sharedStrings) — fixed in WO-0004B, fix present at `session.ts:629`; G04 14/14.
- openpyxl numeric character references (`&#48264;`) shown raw — fixed with `decodeXmlCharRefs()` (WO-0004B, recorded).
- Cell edit recomputing other cells' formatting / extra xf entries — fixed by preserving original `s` (WO-0004B, recorded).
- Mobile 390 px overflow 69 px; command panel hidden ≤860 px — fixed (WO-0004B, recorded).

## 4. Unverified and BLOCKED items

| Item | Status | Reason / next step |
| --- | --- | --- |
| F01 — Tauri WebView GUI execution + G10 parity | NOT RUN | No display/WebView in this environment. Real-device run (Windows/macOS GUI session with the harness) required. |
| F02 — install → first run, startup time, RAM, idle CPU | NOT RUN | No Windows/macOS in this environment. Installers were built (evidence verified); installation and runtime metrics need a real machine. Code signing/notarization also NOT RUN (no certificate). |
| F08 — MB-scale large-file performance + peak memory | NOT VERIFIED | Largest measured file is ~70 KB / 2,001 rows; no MB-scale fixture or peak-memory measurement exists. PO decision needed (see §1 F08). |
| Test-suite / build / E2E re-execution | NOT RUN | No local checkout in this environment (execution-risk stop rule). Recorded results were cross-checked, not re-run. |
| Gate-a6 manifest digest recomputation | NOT RUN | Digests in the matrix/manifest were not recomputed locally; function counts were verified from catalog source instead. |

## 5. Latest integrated SHA

- Audit baseline (WO Target SHA): `dc4533eaab418b96af9ea250733ac0b6cf408fcf` — `feat(wo-0005b)` (Tauri desktop shell, file-access adapter, Win/macOS packaging, Gate B5), PR #34.
- Beta HEAD at report time: `7ddde5c37d5fac4ac2082bce71248db2ffa823ea` — docs-only (protocol init + Muse ACK). No product code after the baseline.
- Manifest's recorded SHA (`deb0aa0`) is stale — see QF-002.

## 6. R1.0 Release Readiness — as observed, NOT declared

Muse does not declare release readiness; that decision rests with the PO. Observations for the PO's decision:

- **Engines (PPTX/DOCX/XLSX):** the recorded evidence is strong and internally consistent (527 unit + 108 E2E + preservation 35/35 + OOXML oracle 48+1 + parity 16/16), and the one prior contract defect (XC-07) was verified fixed in code. No engine defect was found in this QA.
- **Desktop:** the shell builds on Windows and macOS (installers produced, hashes recorded) and file-access parity is measured 4/4 across runtimes — but the product has **never been launched in its own WebView** (G10 PENDING_B) and has never been installed or run on a real machine (F02). The desktop half of "Desktop (Tauri)" is unverified at runtime.
- **Release record:** the manifest does not describe the baseline (QF-002). Until it is regenerated, the RC has no trustworthy release record.
- **Docs:** README misstates the baseline and the engine size (QF-003).
- **Web UX:** one confirmed defect (QF-001) — slow file selection is silently dropped in the browser.

Suggested PO decision points: (1) accept QF-001/002/003 fixes via A/B FIX_REPORTs and re-verify; (2) run F01/F02 on a real Windows/macOS machine (or accept as documented residual with the RC); (3) decide whether MB-scale performance verification (F08) is required for R1.0 or accepted as a gap.

## 7. Protocol operation result

- Protocol v1.0 operated as designed for the intake (ACK MUSE-ACK-20261212-001, commit `7ddde5c3`, verified on beta).
- During this execution: `docs/collaboration/pickle-a/` and `docs/collaboration/pickle-b/` never materialized — no FIX_REPORT, CHANGE_NOTICE, or any message from A/B arrived. The three QA_FINDINGs above are the first outbound messages after the ACK.
- No push conflict occurred. Writes to this repo succeeded (ACK commit, this report's commit).
- One protocol gap found in practice: the type enum has no "final report" type — this report is filed as Type ACK (closing response to the PO's REQUEST), with the mapping stated in its header.
- No message was re-processed; no message was overwritten.
