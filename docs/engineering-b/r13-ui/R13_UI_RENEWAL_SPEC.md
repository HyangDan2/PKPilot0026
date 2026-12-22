# R1.3 UI Renewal — Gate 1 Spec (WO-R13-B)

- Issue: `HyangDan2/PKPilot0026#76` — `[WO-PK0026-R13-0001] R1.3 Minimum Office Workbench Renewal`
- Role: Pickle B (Frontend & Product Integration) · branch `feat/r13-b-ui`
- Baseline: `beta@acf194da6d46b0f2c3426d0470e223d8966a5405`
- Scope: Gate 1 = capability/UI alignment + working spec/screens. Every edit below calls the Common Engine (`XlsxDocument.execute` / `OfficeDocument.execute`) — the UI carries no business/data mutation logic of its own.
- Gate 1 boundary: only operations with an existing engine contract are wired. Missing minimum operations are listed in §4 (API dependency table) and requested from Pickle A in `#76` — no dead buttons, no client-side XML/OOXML mutation.
- **Pickle A (`WO-R13-A`) handoff received while Gate 1 was in flight**: `feat/r13-a-engine@46e0042` (Draft PR #77) adds Contract v1.3.0 additive — 106 → 118 functions, +12 ops (XLSX rows/cols insert·delete, PPTX shape.add/setFill/setLine/text.format, DOCX paragraph.format/pageBreak.insert/table.insertColumn·deleteColumn). Those ops are **not on `beta@acf194d`**; per Acting-PO steering, this branch stays clean on `beta@acf194d` and finishes Gate 1 first. **Gate 2 UI wiring will stack/rebase on `feat/r13-a-engine` right after Gate 1** — see §4 for the exact mapping and wiring plan for all 12 ops.

---

## 1. Audit — current defects (baseline `acf194d`, `apps/workbench/`)

Line numbers are from the baseline files at `apps/workbench/src/`.

### 1.1 Duplicate hamburgers / navigation vs File actions mixed

| # | Defect | Evidence |
|---|--------|----------|
| D1 | Two different "hamburger-like" navigation entry points and no File menu: the left-panel toggle is a hamburger icon inside the **document toolbar** (`Toolbar.tsx:138-146`, `panel-left-toggle`, `Icon name="menu"`), while the only file-ish actions (CSV export, developer-mode toggle) live behind a **"더보기" (⋯) menu in the header** (`Header.tsx:119-171`, `more-menu`). | `Toolbar.tsx:138-146`, `Header.tsx:119-171` |
| D2 | A third hamburger icon appears in the collapsed Explorer rail (`Explorer.tsx:166-177`, `Icon name="menu"`), so "navigation toggle" is visually duplicated in three places (toolbar, rail, panel collapse chevron). | `Explorer.tsx:171-179`, `Explorer.tsx:190-199` |
| D3 | Navigation (panel) toggle and document actions are in the same toolbar group (`Toolbar.tsx:137-161`) — clicking the hamburger looks like a "file menu" action on first use. | `Toolbar.tsx:136-161` |
| D4 | No **File** or **Edit** menu at all. New/Open/Save are loose buttons (`Toolbar.tsx:163-260`); Save has no visible "unsaved/dirty" wording on the button; "Save as" and "Close" have no entry point; Undo/Redo exist only as icon buttons (`Toolbar.tsx:275-296`) — no menu grouping, no shortcuts listed. | `Toolbar.tsx:163-296` |
| D5 | Menu popovers are ad-hoc: `Header` and `Toolbar` each implement their own outside-click/Esc listener (`Header.tsx:54-70`, `Toolbar.tsx:104-120`) with **no focus handling** (focus is not moved into the menu, not returned to the trigger, no arrow keys, no `aria-activedescendant`), and the "새로 만들기" popover has no `aria-label`. | `Header.tsx:54-70`, `Toolbar.tsx:104-120`, `Toolbar.tsx:185-236` |
| D6 | Normal mode still shows engineering/debug chrome: the header shows metrics chips (`Header.tsx:86-108` only in dev), the toolbars show `range-bar` row in dev, and the **ObjectTools form** (`ObjectTools.tsx` — labels include the raw `functionId`) is rendered in normal mode whenever a PPTX shape is selected (`App.tsx:2806-2811`). In normal mode there is no `functionId`-free way to reach PPTX slide / DOCX paragraph tools: they are only reachable through the **developer** Explorer tree (`Explorer.tsx:212-214`) → `onSelectNode` → `toolsFor` (`App.tsx:2441`). | `App.tsx:2806-2811`, `Explorer.tsx:212-214`, `ObjectTools.tsx:97-105` |
| D7 | `commands.ts` still declares `pptx add-slide` as "unsupported" (`commands.ts:120-127`) although `pptx.slide.add` exists in the engine — a stale capability label in the developer command panel. | `commands.ts:120-127` vs `packages/pptx/src/document.ts:2853` |

### 1.2 XLSX — cell focus / edit-state keyboard defects

| # | Defect | Evidence |
|---|--------|----------|
| X1 | Keyboard navigation is bound to the scroll container `div.sheet__scroll[tabIndex=0]` (`Preview.tsx:371-375`, `handleKeyDown` `Preview.tsx:224-256`). A `mousedown` on a cell does not move focus to the container: it only calls `onSelectCell` (`Preview.tsx:439-446`). On browsers that do not focus `<button>` on click (Safari/WebKit, macOS WebView) or when the click lands on the `<td>` (outside the inner button) the active element stays `BODY`, so **arrow keys do nothing after clicking a cell**. | `Preview.tsx:371-375`, `439-446` |
| X2 | After inline editing ends (`Enter`/`Tab`/`Esc` in the cell editor, `Preview.tsx:259-286`) the `<input class="grid__editor">` unmounts (`setInline(false)`) and focus falls to `BODY` — verified in Chromium: after click C5 → double-click → Enter, `document.activeElement` is `BODY` and the next `ArrowDown` does not move the selection. | `Preview.tsx:259-286`, `Preview.tsx:465-482` |
| X3 | Formula-bar commit (`Preview.tsx:347-359`, `⏎` in `.formula-bar__input`) leaves focus in the formula input. The next arrow keys move the text caret in the input (or do nothing) instead of moving the cell selection — mainstream spreadsheet behaviour returns focus to the grid. | `Preview.tsx:337-359` |
| X4 | Clicking a cell fires `onMouseDown` (select) **and** `onClick` (select again + `setInline(false)`, `Preview.tsx:449-453`), and the window-level `mouseup` only clears the drag flag — there is no single owner of "selection → focus". | `Preview.tsx:210-217`, `439-453` |
| X5 | No context-aware selection state for the inspector: selection is only exposed as a cell address; there is no normal-mode panel showing the cell/formula/style summary. | `App.tsx:2441-2448` (ObjectTools only for PPTX/DOCX) |
| X6 | IME guard exists (`use-ime-guard.ts`, `Preview.tsx:100`, `ime.shouldIgnoreKey` at `Preview.tsx:227/260/345`) — must be preserved as-is; the focus fix below only changes *where* focus lands, never the composition guard order. | `Preview.tsx:100`, `227`, `259-262`, `345` |

### 1.3 PPTX — normal-mode editing access missing / workspace clarity

| # | Defect | Evidence |
|---|--------|----------|
| P1 | Slide-level operations (add / duplicate / delete / move) exist in the engine (`pptx.slide.add`, `.duplicate`, `.delete`, `.move` — `packages/pptx/src/document.ts`) and in the developer `ObjectTools` list (`object-tools.ts:105-168`), but in **normal mode there is no visible control**. `pptx.slide.add` is even labelled unsupported in `commands.ts:120-127`. | `object-tools.ts:105-168`, `commands.ts:120-127`, `App.tsx:2806` |
| P2 | `pptx.shape.addTextBox` exists in the engine (`packages/pptx/src/document.ts:1068-1070`, schema `SHAPE_ADD_TEXTBOX_INPUT_SCHEMA` `schemas.ts:204-220`) but has **no entry in `object-tools.ts`** → the UI cannot add a text box at all. | `packages/pptx/src/document.ts:1068-1070`, `object-tools.ts:170-260` |
| P3 | The shape toolbar only appears after a canvas click (`PptxPreview.tsx:749-775`) and is a floating list of 7 text buttons without grouping; text is exposed only through the bottom `office__runs` table (`OfficeDocumentView.tsx:500-545`) which is collapsed in normal mode and reads like a debug table. | `PptxPreview.tsx:749-775`, `OfficeDocumentView.tsx:500-512` |
| P4 | The slide workspace is only a horizontal tab strip (`OfficeDocumentView.tsx:446-463`); there are no **slide thumbnails**, so slide order / content is not visible at a glance. The canvas itself has no slide counter or clear separation from the note line. | `OfficeDocumentView.tsx:446-463`, `PptxPreview.tsx:778-784` |
| P5 | In normal mode the `ppt` note line exposes geometry data ("13.33″ × 7.50″", "N개 요소 배치") — acceptable, but it mixes with the developer measurements; the slide stage padding is uniform with no distinct slide canvas backdrop. | `PptxPreview.tsx:778-784`, `app.css:1624-1660` |

### 1.4 DOCX — continuous page, no page proportions/margins

| # | Defect | Evidence |
|---|--------|----------|
| W1 | `DocxPreview` renders one continuous `div.docx-page` with a fixed 794px width (`DocxPreview.tsx:75`, `199`) and a CSS `padding: 44px 48px` (`app.css:1882-1893`). It **ignores the document's real section page size and margins** (`docx.section.inspect` exists: `packages/docx/src/document.ts:662-690` returns `pageSize{width,height,orientation}` + `margins` in twips). | `DocxPreview.tsx:75`, `199`, `app.css:1882-1893` |
| W2 | No page height → the page sheet is infinitely long ("long continuous page"); no visible page breaks, no page count, no paper framing. A landscape document, Letter, or A4-with-custom-margins document all render identically. | `DocxPreview.tsx:199-297` |
| W3 | Paragraph/table operations (`docx.paragraph.insert`, `.delete`, `docx.table.insertRow`, `.deleteRow`) exist in the engine but are unreachable in normal mode (`ObjectTools` is dev/selection only, see D6). | `object-tools.ts:262-360`, `App.tsx:2806` |
| W4 | Page setup (orientation/size/margins) is available in the engine (`docx.section.setPage` — `packages/docx/src/document.ts:823-825`, `1085-1097`) but only as a raw twips form in the developer tool list (`object-tools.ts:334-356`). | `object-tools.ts:334-356` |
| W5 | The DOCX note line ("문단 N개 · 표 M개 · 미지원: …") is fine but there is no page/section status. | `DocxPreview.tsx:300-306` |

### 1.5 Shared chrome — whitespace / responsiveness

| # | Defect | Evidence |
|---|--------|----------|
| S1 | No document-specific toolbar area: XLSX has a compact range group inside the toolbar (`App.tsx:2655-2675`), but PPTX/DOCX toolbars are the same generic toolbar as XLSX (new/open/save/undo/redo/zoom) with **no document actions**. | `Toolbar.tsx:122-421`, `App.tsx:2603-2677` |
| S2 | No contextual inspector in normal mode (the existing `Inspector` is developer-only: `App.tsx:2824-2839`). In normal mode selecting a cell/shape/paragraph gives no property view. | `App.tsx:2608`, `2824-2839` |
| S3 | `StatusBar` shows selection info and notice text, but no "unsaved" wording near the save button; dirty state lives only in the header badge (`Header.tsx:94-108`) and the Save button always reads "저장". | `Header.tsx:94-108`, `Toolbar.tsx:248-260` |
| S4 | Toolbar spacing at 390px relies on flex wrapping (`app.css:2924-2960`); `btn-new`, `btn-open`, `btn-export`, `panel-left-toggle` must remain reachable (verified by `wo-ui-0001-p1.spec.ts`). Any renewed header must keep these within the viewport. | `app.css:2905-3037` |

---

## 2. Renewed design (Gate 1)

### 2.1 Shared header (single 40px row — no extra chrome rows)

Layout, left → right:

1. **Navigation toggle** (`panel-left-toggle`) — the *only* nav toggle. Uses a sidebar glyph (new `sidebar` icon, not hamburger). On mobile it opens the Explorer drawer as today.
2. **Brand mark** (HD² + "Office Standalone"; title hidden ≤640px).
3. **Menu bar** — two menus, mainstream label order:
   - **파일** (`file-menu-button` → `file-menu`)
     - 새로 만들기 ▸ (스프레드시트 `.xlsx` `btn-new-workbook`, 프레젠테이션 `.pptx` `btn-new-pptx`, 문서 `.docx` `btn-new-docx`) — nested submenu with hover/focus/ArrowRight/ArrowLeft/Esc.
     - 열기… `Ctrl+O` (`menu-open`)
     - 저장 `Ctrl+S` (`menu-save`) — label flips to "저장(편집됨)" when dirty.
     - CSV로 내보내기 (XLSX only, `menu-export-csv`) — moved here from the ⋯ menu.
     - 닫기 — not present, see §4 (needs engine/workflow contract for "close without new".
   - **편집** (`edit-menu-button` → `edit-menu`)
     - 되돌리기 `Ctrl+Z` / 다시 실행 `Ctrl+Shift+Z` (disabled by `canUndo`/`canRedo` — real engine history).
     - XLSX only: 잘라내기 / 복사 / 붙여넣기 — dispatch the same `Preview` clipboard handlers (`xlsx.range.*` path); hidden for PPTX/DOCX where clipboard is browser-native inside the inline textarea.
     - XLSX only: 내용 지우기 (existing `xlsx.range.clear` path).
     - For PPTX/DOCX a hint line says "텍스트 편집 중에는 브라우저 기본 단축키(Ctrl+C/V)를 사용합니다." — no fake item.
   - Menu behaviour (shared hook `use-menu.ts`): trigger `aria-haspopup="menu"`, `aria-expanded`; menu `role="menu"`; items `role="menuitem"`; **ArrowUp/Down/Home/End** move focus, **ArrowRight/Left** open/close the submenu, **Enter/Space** activate, **Esc** closes and returns focus to the trigger, **outside pointerdown** closes. Focus moves to the first enabled item on open.
4. **Document title** (`header-file`) — name + " · 편집됨" (unchanged testids).
5. **Save state pill** (`save-state`, `data-state=saved|dirty|saving|error`) — unchanged wording.
6. Right cluster: developer chips (dev only), theme toggle, **⋯ more menu** (`more-menu`) with only 개발자 모드 toggle (`mode-toggle`) + hint. CSV export leaves this menu (goes to File).

The toolbar keeps `btn-new` (opens the same 새로 만들기 popover, kept for existing E2E and mobile reach — it is the "quick new" affordance), `btn-open`, `btn-export`.

### 2.2 Document-specific toolbar (compact, grouped, real ops only)

Second row (`.toolbar`, height 32px desktop; wraps ≤2 rows at ≤860px):

- **Common group** (all formats): `btn-new` ▾, `btn-open`, `btn-export` (label shows `저장` / `저장 ●` when dirty), Undo/Redo, zoom group, `context-inspector-toggle` ("속성", `aria-pressed`), plus mobile pane switch (dev only).
- **XLSX group** (today's `RangeBar` compact group, unchanged ops): address chip, Bold, Color, Fill preset + apply, Number format + apply, Merge, Unmerge, Clear (`xlsx.range.style|merge|unmerge|clear`). New: nothing that the engine does not have (row/col insert pending A — §4).
- **PPTX group** (`data-testid="pptx-toolbar"`):
  - Slide: `pptx-slide-add` (`pptx.slide.add` — appends a blank layout slide after the current one, engine decides layout), `pptx-slide-duplicate` (`pptx.slide.duplicate`), `pptx-slide-delete` (`pptx.slide.delete`, disabled when only 1 slide), `pptx-slide-up` / `pptx-slide-down` (`pptx.slide.move` toIndex−1/+1).
  - Insert: `pptx-add-textbox` (`pptx.shape.addTextBox`, default 4″×1.2″ at 1″/1″ on the current slide, text "텍스트 상자").
  - Shape (enabled only when `selectedShapeId`): `pptx-shape-edit-text` (opens inline editor of the first shape via existing flow), `pptx-shape-duplicate` (`pptx.shape.duplicate`), `pptx-shape-front`/`back` (`pptx.shape.setZOrder`), `pptx-shape-delete` (`pptx.shape.delete`). Existing per-shape toolbar inside the canvas stays.
- **DOCX group** (`data-testid="docx-toolbar"`):
  - `docx-paragraph-add` (`docx.paragraph.insert` at end with empty text — creates an empty paragraph the user can double-click and edit; engine op, no local mutation), `docx-paragraph-delete` (deletes the selected body paragraph, disabled until one is selected; `docx.paragraph.delete`), `docx-paragraph-insert-after` (inserts an empty paragraph after the selected paragraph).
  - Table (enabled when a table block is selected): `docx-table-add-row` (`docx.table.insertRow` at end), `docx-table-delete-row` (deletes the last row unless a row is specified — request uses the selected table index; disabled when 1 row left is enforced by the engine's own rejection, surfaced as notice).
  - Page: `docx-orientation-toggle` — 세로 ↔ 가로 via `docx.section.setPage` (`orientation`), width/height swapped from the inspected page size; `docx-margins-toggle` — 보통/좁게 preset via `docx.section.setPage` `margins` (twips). Real engine ops; current values read from `docx.section.inspect`.

All toolbar actions go through `runOfficeOps`/`applyOfficeEdit` (PPTX/DOCX) or `doc.execute` (XLSX) → engine history → dirty re-evaluation. Failures surface in `status-notice`; no optimistic local state.

### 2.3 XLSX grid focus & keyboard (fix X1–X4, preserve IME)

- `Preview` keeps a `gridRef` to `div.sheet__scroll`.
- `focusGrid()` helper: `gridRef.current?.focus({ preventScroll: true })`.
- Cell `onMouseDown`: select cell, `setInline(false)`, then `focusGrid()` (on the same gesture — focus lands on the grid container, not the inner button; the inner button becomes `tabIndex=-1` except the selected cell keeps `0` for screen readers, but focus stays on the container so one keydown handler owns navigation).
- Inline editor: on `Enter`/`Tab`/`Esc` → commit/cancel → navigate → `setInline(false)` → **`requestAnimationFrame(focusGrid)`** so focus lands on the grid after the editor unmounts (verified by `document.activeElement === .sheet__scroll`).
- Formula bar: on `Enter`/`Esc` → commit/cancel → `focusGrid()` (keeps Excel-like return to grid). Clicking the formula bar still focuses the input.
- Row/column header clicks (new): clicking a column header `<th>` selects the whole column range (`range.from/to`), clicking a row header selects the row — pure selection state (`onSelectCell`), no engine op; improves spreadsheet familiarity.
- IME: unchanged order — `ime.shouldIgnoreKey(event)` first in `handleKeyDown`, `handleEditorKey`, formula-bar and editor inputs. No change to `use-ime-guard` or `composition.ts`.
- `data-testid="grid-scroll"` added for tests; `sheet-grid` / `cell-input` / `cell-editor` unchanged.

### 2.4 Contextual inspector (normal mode, toggleable)

- New `ContextPanel` rendered in the right grid column when `contextOpen` (desktop) or as a drawer `data-pane="context"` (mobile). Toggle: toolbar `context-inspector-toggle` (also in View? no — keep one). Default closed → `pane-inspector` count stays 0 in normal mode (existing E2E P1 preserved). `data-testid="context-inspector"`.
- Content is normal-mode wording only (no `functionId`, no `파트`, no `리비전`):
  - **XLSX**: selected address + value/formula + style summary (bold/italic/fill/number format) + sheet info (name, rows×cols) + sheet actions 시트 추가 / 복제 / 이름 바꾸기 / 삭제 (same Engine-backed handlers as Explorer's `sheetActions`) + 병합/해제/지우기.
  - **PPTX**: current slide N/M + selected shape kind/size/position (inches, friendly labels) + the same shape actions as the toolbar (edit text, duplicate, z-order, delete).
  - **DOCX**: selected paragraph (number, style, text preview) or selected table (rows×cols) + paragraph/table actions + page setup summary (page size/orientation/margins from `docx.section.inspect`).
- The developer `Inspector` is unchanged and keeps its own testids (`pane-inspector`).

### 2.5 DOCX page sheet (realistic page, margin framing, measured pagination)

- New pure lib `lib/docx-pages.ts`:
  - `pageMetrics(section)` → `{ widthTwips, heightTwips, margins{top,right,bottom,left} }` with A4 defaults (11906×16838 twips, margins 1440 top/bottom, 1800 left/right) when the document has no `w:pgSz`/`w:pgMar`.
  - `paginateDocx(blocks, heights, contentHeightPx)` → `Array<{ index, blocks }>`: greedy fill by measured block heights; a block with `hasSectionBreak` ends its page; never splits a block across pages (a block taller than one page gets its own page and the sheet grows — honest approximation, no fake clipping).
- `OfficeDocumentView` calls `doc.execute('docx.section.inspect', { partName })` (read-only engine call) after revision changes and passes `pageMetrics` to `DocxPreview`.
- `DocxPreview`:
  - Renders a stack of **page sheets** (`div.docx-page-sheet`, `data-testid="docx-page-0…"`) sized `widthTwips/15 * scale` × `heightTwips/15 * scale` px (1 twip = 1/15 px at 96 dpi), white paper on the neutral stage, drop shadow, and a **margin frame** (`div.docx-page-margins`, dashed guide at the margin boundary while not printing) with the content padded to the real margins.
  - Measurement: renders all blocks inside their sheets; a `useLayoutEffect` measures each block's offsetHeight (`[data-block-key]`) at scale=1 base and recomputes pages when heights change (while not inline-editing, to avoid remounting the textarea under the user). One extra render settles it.
  - Zoom/fit already scales via `effectiveZoom` (`OfficeDocumentView.tsx:150-151`); page sheets scale linearly so fit-to-width keeps 0 horizontal overflow on 390px.
  - Footer note keeps `docx-preview-note` ("문단 N개 · 표 M개", unsupported list) and adds page count ("페이지 K장" — approximation label "근사 페이지" in title).
  - Editing unchanged: double-click paragraph → textarea, Enter split, Backspace merge, IME guard.
- Section page changes through `docx.section.setPage` trigger `revision` → re-inspect → new page metrics → re-paginate.

### 2.6 PPTX slide thumbnail rail + canvas

- `OfficeDocumentView` for PPTX renders a left **thumbnail rail** (`data-testid="pptx-thumbnails"`) with one button per slide (`data-testid="office-group-N"`, `role="tab"`, `aria-selected` — same testids/roles as today's tab strip so existing E2E keeps working) containing a scaled mini-slide (`buildSlidePreview(doc, index, slideSize)` from existing preview data, no extra engine reads beyond the cached `slides()` summary). Thumbnails show shape boxes + plain text at ~0.14 scale.
- The top `role="tablist"` strip is removed for PPTX (no duplicate navigation); DOCX keeps its section tabs.
- Canvas: `slide` gets a clearer stage (neutral dotted backdrop kept, slide sits on a shadowed canvas, slide counter chip `슬라이드 N / M` in the corner, `data-testid="pptx-slide-counter"`). The floating `pptx-shape-toolbar` is kept but grouped with separators; the per-document toolbar (§2.2) holds the same ops for discoverability.
- `pptx-preview-note` text is kept (existing E2E asserts "개 요소" and no "그룹 도형"), but geometry-only text moves into the developer inspector.

### 2.7 Responsive

- ≤860px: header stays one row; brand title hidden; menu triggers show short labels; toolbar wraps to ≤2 rows (existing P1 assertion); context inspector becomes a right drawer (`data-pane="context"`), backdrop closes it; thumbnail rail collapses to a horizontal strip above the canvas.
- Light/dark: all new surfaces use tokens (`--surface`, `--border`, `--accent`, `--background`); the white paper/slide surfaces stay white in dark mode (as today) with token border/shadow.

---

## 3. Verification plan (Gate 1)

| Check | Command | Expected |
|---|---|---|
| Typecheck | `npm run typecheck` | exit 0 |
| Build | `npm run build` | exit 0, no `.map` in public dist |
| Unit | `npx vitest run` | all pass (baseline 994 + new R1.3 unit tests for `docx-pages`, menu keys) |
| Browser E2E | `npx playwright test --workers=1` | existing 218 + new `r13-b-ui.spec.ts` pass |
| New E2E `tests/e2e/r13-b-ui.spec.ts` | — | File/Edit menus (Esc, outside click, focus return, dirty save label), XLSX click→arrow, edit→Enter→arrow, formula bar→arrow, header row/col select, PPTX thumbnails/slide add/duplicate/delete/textbox, DOCX page sheet dimensions/margins/orientation, context inspector, 3 formats × light/dark × 1440/390 no horizontal overflow, no console/page errors |
| Screenshots | `R13_B_SHOTS=<dir>` via spec or script | XLSX/PPTX/DOCX × desktop light/dark + narrow → copied to `/workspace/downloads/r13_b_*.png` |
| OS native GUI / real Korean IME / Desktop G10 / MS Office | — | **NOT RUN** (bounded environment) |

---

## 4. API dependency table — Pickle B ↔ Pickle A (WO-R13-A)

> **Pickle A Gate 1 handoff (verified on GitHub, `#issuecomment-7958997935`, candidate `feat/r13-a-engine@46e00423394ed346e8dc9745c6b2c13d444e565c`, Draft PR #77):**
> Contract **v1.3.0 additive (`amending`)** — existing 106 functions unchanged, **+12 new functions = 118**
> (PPTX 51 · DOCX 42 · XLSX 25). All new functions go through the existing `doc.execute()`,
> `doc.undo()/redo()`, `*.transaction.*`, `*.batch.execute`. They are **not on `beta@acf194d` yet** —
> Gate 1 (this branch, base `beta@acf194d`) wires only the R1.2 surface that is on `beta`.
> **Gate 2 UI wiring will stack/rebase on `feat/r13-a-engine` right after Gate 1 closes** and turn the
> REQUESTED rows below into wired normal-mode controls with no contract change.
> Pickle A fixtures (on `feat/r13-a-engine`): `fixtures/xlsx/r13-structure-small.xlsx`,
> `fixtures/pptx/base-deck.pptx`, `fixtures/docx/base-report.docx`.

Legend: **WIRED (Gate 1)** = used by this branch's UI on `beta@acf194d` now; **READY-UNWIRED** = engine op exists on `beta` but Gate 1 doesn't surface it in normal mode yet; **READY on A (Gate 2)** = new v1.3.0 op on `feat/r13-a-engine@46e0042`, UI wiring stacked in Gate 2; **UNAPPLIED** = no engine contract yet, not exposed in UI (no dead buttons).

### 4.1 XLSX

| Minimum op (§0) | Engine function | Status | Notes / Gate 2 wiring plan |
|---|---|---|---|
| Sheet tabs / add / rename / delete / duplicate | `xlsx.sheet.list/read/add/rename/remove` (+ duplicate via `xlsx-session.ts`) | WIRED (Gate 1) | toolbar/Explorer/context panel |
| Cell/range selection, arrows/Tab/Enter | UI + `xlsx.cell.set` / `xlsx.range.set` | WIRED (Gate 1 — focus fixed) | click/edit/Enter/formula-bar return focus to grid; row/col header range selection |
| Formula bar edit | `xlsx.cell.set` | WIRED (Gate 1) | focus returns to grid after commit |
| Font/number/alignment/border/fill formatting | `xlsx.range.style` | WIRED (Gate 1: bold/color/fill/numFmt) | v1.3.0 note: engine supports **7 fields** — `bold/italic/underline/color/fill/numFmt/align`; border·font family·font size are out of R1.3 scope. Gate 2 can surface `align`/`italic`/`underline` in the format group. |
| Merge/unmerge, clear | `xlsx.range.merge/unmerge/clear` | WIRED (Gate 1) | |
| Undo/redo, transactions, batch | `xlsx.history.*`, `xlsx.transaction.*`, `xlsx.batch.execute` | WIRED | |
| Style compaction | `xlsx.styles.compact` | READY-UNWIRED (dev) | |
| **Row insert/delete** | `xlsx.rows.insert`, `xlsx.rows.delete` | **READY on A (Gate 2)** | request `{ sheet: string, at: number /*1-based*/, count?: number /*1..1000, default 1*/ }` → `{ sheet, kind:'rows', op:'insert'\|'delete', at, count, movedCells, removedCells, formulaCells, merges, changedParts }`. Formulas (`#REF!` / range shrink / cross-sheet `Sheet!A1`), merges, column defs, `calcChain.xml` handled by engine. Gate 2 UI: 행 삽입/삭제 buttons in the XLSX group using the current selection row; show `UNSUPPORTED_FEATURE` as “이 시트는 표/조건부 서식 등 보존 객체가 있어 행·열을 이동할 수 없습니다” using `error.details.reason` (`unsupported-sheet-feature` / `unsupported-cross-sheet-reference`). |
| **Column insert/delete** | `xlsx.cols.insert`, `xlsx.cols.delete` | **READY on A (Gate 2)** | same request/response shape with `kind:'cols'`; same error surface. Gate 2 UI: 열 삽입/삭제 buttons. |
| Basic alignment/italic/underline toggles | `xlsx.range.style` (align/italic/underline) | READY-UNWIRED | Gate 2 UI if PO wants; no new contract needed. |

### 4.2 PPTX

| Minimum op (§0) | Engine function | Status | Notes / Gate 2 wiring plan |
|---|---|---|---|
| Slide thumbnails/navigation | `slides()` + `buildSlidePreview` (UI) | WIRED (Gate 1) | thumbnail rail (wide) / top filmstrip (≤1360px, mobile); testid `office-group-N` preserved |
| Create/delete/duplicate/reorder slides | `pptx.slide.add`, `.delete`, `.duplicate`, `.move` | WIRED (Gate 1) | toolbar + context panel; last-slide delete disabled in UI (`pptx.slide.delete` rejects) |
| Text box add | `pptx.shape.addTextBox` | WIRED (Gate 1) | `+ 텍스트 상자` (1″/1″, 4″×1.2″, text “텍스트 상자”) |
| Text edit / paragraph split/merge/paste | `pptx.text.edit`, `pptx.shape.setText`, `pptx.paragraph.split/merge/insert` | WIRED | existing + toolbar `텍스트 편집` request |
| Select/move/resize/rotate, duplicate/delete/z-order | `pptx.shape.setGeometry/duplicate/delete/setZOrder` | WIRED (Gate 1) | toolbar (tb-*) + canvas + context panel |
| Table cell + row ops, notes, image alt/replace, chart series/title | `pptx.table.*`, `pptx.notes.*`, `pptx.image.*`, `pptx.chart.setSeries/setTitle` | READY-UNWIRED (dev tool on `beta`) | Gate 2 normal-mode surface |
| **Basic shapes add** (rect/roundRect/ellipse/triangle/diamond/pentagon/hexagon/rightArrow/line) | `pptx.shape.add` | **READY on A (Gate 2)** | request `{ slideIndex, prst, x, y, cx, cy (EMU), rotation?, name?, text? \| paragraphs?, fill?: '#RRGGBB'\|'none', line?: { color?, widthPt?, none? } }` → `{ slideIndex, partName, shapeId, ref }`. Gate 2 UI: 도형 ▾ picker in PPTX toolbar (shape add then select new `shapeId`). |
| **Fill / line formatting** | `pptx.shape.setFill`, `pptx.shape.setLine` | **READY on A (Gate 2)** | `setFill { 대상, fill: {kind:'solid',color} \| {kind:'none'} }`; `setLine { 대상, line: { color?, widthPt? 0..1584, none? } }` → `ShapeRefValue + changed`. Gate 2 UI: color swatches in context panel for selected shape. |
| **Text/font/align formatting** | `pptx.text.format` | **READY on A (Gate 2)** | request `{ 대상, paragraphIndex?, runIndex?, align?, fontSizePt?, bold?, italic?, underline?, color?, fontFamily? }` (≥1 field; `runIndex` needs `paragraphIndex`) → `ShapeRefValue + { changed, paragraphs, runs }`. Errors: picture/table/group `UNSUPPORTED_FEATURE`, missing paragraph/run `TARGET_NOT_FOUND`. Gate 2 UI: selected-shape text format group (B/I/U, size, color, align). |
| Slide delete of last slide | `pptx.slide.delete` | WIRED | UI disables when 1 slide |
| Stale capability label in developer command panel | `commands.ts:120-127` says `pptx add-slide` unsupported though `pptx.slide.add` exists | Known (dev panel only) | Left unchanged in Gate 1 to keep dev E2E (`workbench-b2` asserts the option text); Gate 2 will reconcile the command list against `capability.inventory`. |

### 4.3 DOCX

| Minimum op (§0) | Engine function | Status | Notes / Gate 2 wiring plan |
|---|---|---|---|
| Page width/height/margins/section settings | `docx.section.inspect`, `docx.section.setPage` | WIRED (Gate 1) | page sheets from real `w:pgSz`/`w:pgMar` (twips ÷ 15 px); orientation toggle (portrait↔landscape with swapped w/h) + margin preset (보통 1440 / 좁게 720 twips) in toolbar + context panel |
| Page breaks/pagination with scroll/zoom | UI approximation (`lib/docx-pages.ts`, measured block heights) + `hasSectionBreak` | WIRED (Gate 1 — approximate, labelled “근사”) | fit base width now uses real page width (landscape 0 overflow); not Word-perfect fidelity — documented |
| Paragraph edit/insert/delete, split/merge | `docx.paragraph.insert/delete/setText/split/merge`, `docx.text.edit` | WIRED (Gate 1) | toolbar + context panel: 문단 추가/뒤에 추가/문단 삭제 (`docx.paragraph.*`, body group only) |
| Table cell text + row insert/delete | `docx.table.setCellText/insertRow/deleteRow` | WIRED (Gate 1) | context/toolbar 표 행 추가(at clicked row)/표 행 삭제(clicked row) |
| **Table column insert/delete** | `docx.table.insertColumn`, `docx.table.deleteColumn` | **READY on A (Gate 2)** | `insertColumn { table \| ref, at?: number /*이 열 뒤, default last*/, templateCol? }` → `{ table, cols }`; `deleteColumn { table \| ref, col }` → `{ table, cols, deleted }`. Errors: merged cells (`gridSpan`/`vMerge`), missing `tblGrid`, irregular rows → `UNSUPPORTED_FEATURE` (Gate 2 UI: disable column tools and show reason); last column → `INVALID_REQUEST`. |
| **Explicit page break insert** | `docx.pageBreak.insert` | **READY on A (Gate 2)** | request `{ index?: number }` (insert page-break paragraph before this paragraph; omitted = end of body) → `{ partName, index, changed }`. Gate 2 UI: “페이지 나누기” button for the selected paragraph. |
| **Paragraph formatting (font/size/style/align)** | `docx.paragraph.format` | **READY on A (Gate 2)** | request `{ index? \| ref? (one), align?: 'left'\|'center'\|'right'\|'both', styleId?: string\|null, fontFamily?, fontSizePt?, bold?, italic?, underline?, color?: '#RRGGBB'\|null }` (≥1 field) → `{ partName, index, changed, runs }`. Gate 2 UI: DOCX format group + context panel. |
| Header/footer, image replace, page numbering, columns | `docx.headerFooter.*`, `docx.image.replace`, `docx.section.setPageNumbering/setColumns` | READY-UNWIRED (dev tool) | Gate 2 normal-mode surface |
| Undo/redo, transactions, batch | `docx.history.*`, `docx.transaction.*`, `docx.batch.execute` | WIRED | |

### 4.4 Cross-cutting requests to Pickle A

1. **Contract v1.3.0 additive is confirmed** (106 → 118 functions; existing signatures untouched). Gate 2 will rebase `feat/r13-b-ui` stacking on `feat/r13-a-engine@46e0042` (or its merged `beta` equiv) and wire the 12 new ops listed above. No additional API request is needed for the §0 minimum set beyond what A handed off.
2. **Capability inventory** (`pptx.capability.inventory` / `docx.capability.inventory` exist on `beta`; confirm an XLSX equivalent) — Gate 2 will render a normal-mode “지원 범위” card from it instead of the stale `commands.ts` labels (D7).
3. **Fixtures** — B will use A's `r13-structure-small.xlsx`, `base-deck.pptx`, `base-report.docx` in Gate 2 wiring/reopen tests.

**Gate 1 blocker for B: none** — every Gate 1 control above uses an engine API that is already on `beta@acf194d`; the 12 v1.3.0 ops are queued for Gate 2 wiring after stacking on Pickle A's branch.


---

## 5. Gate 1 execution evidence (this candidate)

Environment: local container — Node v24.11.0, Chromium via Playwright 1.66.0 (`PLAYWRIGHT_BROWSERS_PATH=/workspace/pw-browsers`, container shared-lib `LD_LIBRARY_PATH`), `npx playwright test --workers=1` (single worker needed in this container; parallel page setup times out).

| Check | Command | Result |
|---|---|---|
| Typecheck | `npm run typecheck` | PASS (exit 0 — packages · node · apps · adapters · cli) |
| Build | `npm run build` | PASS (Vite production build ~0.4s) |
| Unit | `npx vitest run` | **84 files / 1000 tests passed** (baseline 994 + 6 new `r13-b-docx-pages.test.ts`) |
| Browser E2E (full) | `R13_B_SHOTS=<dir> npx playwright test --workers=1` | **236 passed, 9 skipped, 0 failed** (existing 218 + new `tests/e2e/r13-b-ui.spec.ts` 18) |
| New Gate 1 spec | `tests/e2e/r13-b-ui.spec.ts` | 18/18 — shell/menus, XLSX focus, PPTX thumbnails/slide/shape tools, DOCX page sheet/orientation/table, 3 formats × light/dark × 1440/390 overflow 0 & zero console/page errors |
| Screenshots | `R13_B_SHOTS=/workspace/downloads/r13_shots` → copied to `/workspace/downloads/r13_b_*.png` | 12 matrix shots (xlsx/pptx/docx × desktop/narrow × light/dark) + `r13_b_shell_file_menu.png`, `r13_b_shell_context_panel.png` |
| OS native GUI (Windows/macOS Tauri) | — | **NOT RUN** |
| Real Korean IME (OS-level composition) | — | **NOT RUN** — IME guard order unchanged (`use-ime-guard.ts`, `composition.ts` untouched); browser composition path covered by existing R1.1 IME E2E |
| Desktop G10 / installers | — | **NOT RUN** |
| MS Office / LibreOffice interop | — | **NOT RUN** |

Observed behavior notes (measured in Chromium during Gate 1 verification):
- XLSX: click C5 → `document.activeElement` is `.sheet__scroll`; ArrowRight → D5, ArrowDown → D6. Inline editor Enter → activeElement back to `.sheet__scroll`, next ArrowDown moves selection. Formula-bar Enter → activeElement back to `.sheet__scroll`, next ArrowRight moves selection. Column header B → `B1:B16` range.
- DOCX `complex-report.docx`: `docx.section.inspect` → A4 portrait 794×1123 px page sheets (2 pages approx.), margin frame dashed; orientation toggle → 1123×794 landscape, fit-to-width still 0 overflow; paragraph add 11→12; table cell click → 표 행 추가 → table rows+1 (assertion in spec).
- PPTX `complex-deck.pptx`: 5 thumbnails (left rail at 1440; top filmstrip ≤1360 px to keep canvas fit at 100% for the existing R1.2 font-size assertion at 1280 px); add slide → 6 slides and selects the new slide; add text box selects it and `텍스트 편집` opens the inline editor; shape duplicate/z-order/delete through `pptx.shape.*`.
- Zero `console.error` / `pageerror` across the 18 new E2E cases.
