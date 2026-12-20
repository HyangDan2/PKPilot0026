/**
 * R1.1 Q11 (D3) — 트랜잭션·undo·저장 뒤 저장 배지(dirty) 판정 회귀 테스트.
 *
 * 배지 판정 기준은 "지금 문서가 마지막 저장본과 같은가"다. 실제 PPTX·DOCX 엔진으로
 * begin → 편집(apply) → commit / abort → undo / redo → 저장 경계를 그대로 걸어 본다.
 * 이전에는 `*.transaction.apply`의 래퍼를 `ExecutionResult`처럼 읽다 예외가 나서
 * 편집이 반영됐는데도 dirty 갱신이 빠졌다(D3).
 *
 * 엔진 리비전은 ZIP 컨테이너 바이트 해시라, abort·undo 직후(파트 내용은 저장본 그대로인데
 * 재직렬화 바이트만 다른 경우) 리비전이 달라진다. 그래서 판정은 파트 내용 지문
 * (`contentDigest`)까지 함께 본다 — `isOfficeDirty`의 실제 계약을 그대로 검증한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import type { ExecutionResult } from '@pkpilot0026/contracts';

import { openOfficeDocument } from '../office';
import type { OfficeDocument, OfficeRunView } from '../office';
import { applyOfficeEdit } from '../office-edit';
import { isOfficeDirty, markSaved } from '../save-state';
import type { OfficeSaveMark } from '../save-state';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../../../fixtures/${path}`, import.meta.url))));

const DOCX = fixture('docx/complex-report.docx');
const PPTX = fixture('pptx/complex-deck.pptx');

async function openDoc(kind: 'docx' | 'pptx'): Promise<OfficeDocument> {
  return kind === 'docx'
    ? openOfficeDocument(DOCX, 'complex-report.docx', 'docx')
    : openOfficeDocument(PPTX, 'complex-deck.pptx', 'pptx');
}

async function beginTransaction(doc: OfficeDocument): Promise<string> {
  const begun = await doc.execute(`${doc.kind}.transaction.begin`, {});
  expect(begun.ok).toBe(true);
  if (!begun.ok) throw new Error(begun.error.message);
  return (begun.value as { transactionId: string }).transactionId;
}

function targetRun(doc: OfficeDocument): OfficeRunView {
  const runs = doc.runs(0);
  const run = doc.kind === 'pptx' ? runs[0] : runs.find((candidate) => candidate.text === 'REPLACE_ME_DOCX');
  expect(run).toBeDefined();
  return run as OfficeRunView;
}

function expectOk(result: ExecutionResult<unknown>): Extract<ExecutionResult<unknown>, { ok: true }> {
  if (!result.ok) throw new Error(`${result.error.code}: ${result.error.message}`);
  return result;
}

/** App의 dirty 계산과 같은 입력을 만든다. */
function dirtyAgainst(doc: OfficeDocument, saved: OfficeSaveMark | null): boolean {
  return isOfficeDirty({
    currentRevision: doc.revision(),
    savedRevision: saved?.revision ?? null,
    currentDigest: doc.contentDigest(),
    savedDigest: saved?.digest ?? null,
  });
}

describe('Q11 — DOCX 트랜잭션 중 편집은 저장 배지를 "저장 안 됨"으로, abort·undo는 저장본과 비교한다', () => {
  it('begin → 편집(apply) → commit → undo: 배지가 모든 시점에서 정확하다', async () => {
    const doc = await openDoc('docx');
    const run = targetRun(doc);
    const saved = markSaved(doc);

    expect(dirtyAgainst(doc, saved)).toBe(false);

    const tx = await beginTransaction(doc);
    expect(doc.revision()).toBe(saved.revision);
    expect(dirtyAgainst(doc, saved)).toBe(false);

    // 트랜잭션 apply — 이전 구현에서는 여기서 예외가 나 dirty 갱신이 빠졌다.
    const spec = doc.textRequest(run, '트랜잭션 안 편집');
    const applied = expectOk(await applyOfficeEdit(doc, tx, spec.functionId, spec.request));
    expect(applied.meta.functionId).toBe('docx.text.set');
    expect(applied.meta.changedParts.length).toBeGreaterThan(0);
    expect(applied.meta.revisionAfter).toBe(doc.revision());
    expect(dirtyAgainst(doc, saved)).toBe(true);
    // 엔진 본문에도 반영돼 있다(화면 미리보기와 같은 상태).
    expect(doc.runs(0).some((candidate) => candidate.text === '트랜잭션 안 편집')).toBe(true);

    const committed = await doc.execute('docx.transaction.commit', { transactionId: tx });
    expect(committed.ok).toBe(true);
    // commit은 내용을 바꾸지 않는다 — 저장본과 다르므로 여전히 Dirty.
    expect(dirtyAgainst(doc, saved)).toBe(true);

    const undone = await doc.execute('docx.history.undo', {});
    expect(undone.ok).toBe(true);
    // 파트 내용이 저장본과 같으므로 배지는 "저장됨"이어야 한다(컨테이너 바이트 해시는 달라도).
    expect(doc.contentDigest()).toBe(saved.digest);
    expect(dirtyAgainst(doc, saved)).toBe(false);
  });

  it('begin → 편집 → abort: 시작 시점(저장본)으로 돌아가면 "저장됨"이다', async () => {
    const doc = await openDoc('docx');
    const run = targetRun(doc);
    const saved = markSaved(doc);

    const tx = await beginTransaction(doc);
    const spec = doc.textRequest(run, '되돌릴 편집');
    expectOk(await applyOfficeEdit(doc, tx, spec.functionId, spec.request));
    expect(dirtyAgainst(doc, saved)).toBe(true);

    const aborted = await doc.execute('docx.transaction.abort', { transactionId: tx });
    expect(aborted.ok).toBe(true);
    expect(doc.contentDigest()).toBe(saved.digest);
    expect(dirtyAgainst(doc, saved)).toBe(false);
  });

  it('저장 뒤 새 트랜잭션: commit/abort 경계가 저장본 기준으로 다시 계산된다', async () => {
    const doc = await openDoc('docx');
    const run = targetRun(doc);

    // 직접 편집 → 저장(저장 표식 갱신).
    const spec = doc.textRequest(run, '첫 저장본');
    expectOk(await applyOfficeEdit(doc, null, spec.functionId, spec.request));
    const savedAfterFirstEdit = markSaved(doc);
    expect(dirtyAgainst(doc, savedAfterFirstEdit)).toBe(false);

    // 저장 뒤 첫 편집이 저장 전 단위와 섞이지 않고 새 Dirty가 된다.
    const tx = await beginTransaction(doc);
    const runAfterSave = doc.runs(0).find((candidate) => candidate.text === '첫 저장본');
    expect(runAfterSave).toBeDefined();
    const second = doc.textRequest(runAfterSave as OfficeRunView, '두 번째 편집');
    expectOk(await applyOfficeEdit(doc, tx, second.functionId, second.request));
    expect(dirtyAgainst(doc, savedAfterFirstEdit)).toBe(true);

    await doc.execute('docx.transaction.abort', { transactionId: tx });
    expect(doc.contentDigest()).toBe(savedAfterFirstEdit.digest);
    expect(dirtyAgainst(doc, savedAfterFirstEdit)).toBe(false);
  });

  it('같은 텍스트로 편집하면 변경 파트 0·내용 그대로 — Dirty가 되지 않는다', async () => {
    const doc = await openDoc('docx');
    const run = targetRun(doc);
    const saved = markSaved(doc);

    const spec = doc.textRequest(run, run.text);
    const result = expectOk(await applyOfficeEdit(doc, null, spec.functionId, spec.request));
    expect(result.meta.changedParts).toEqual([]);
    expect(dirtyAgainst(doc, saved)).toBe(false);
  });

  it('undo/redo: 저장본으로 돌아오면 "저장됨", 다시 나가면 "저장 안 됨"', async () => {
    const doc = await openDoc('docx');
    const run = targetRun(doc);
    const original = markSaved(doc);

    const spec = doc.textRequest(run, '되돌리기 대상');
    expectOk(await applyOfficeEdit(doc, null, spec.functionId, spec.request));
    const edited = markSaved(doc);
    expect(edited.digest).not.toBe(original.digest);

    // 저장했다고 가정 — 마지막 저장본 = edited.
    expect(dirtyAgainst(doc, edited)).toBe(false);

    await doc.execute('docx.history.undo', {});
    expect(doc.contentDigest()).toBe(original.digest);
    expect(dirtyAgainst(doc, edited)).toBe(true);
    // 열기 직후로 되돌아온 상태 — 저장본이 original이었다면 "저장됨"이다.
    expect(dirtyAgainst(doc, original)).toBe(false);

    await doc.execute('docx.history.redo', {});
    expect(doc.contentDigest()).toBe(edited.digest);
    expect(dirtyAgainst(doc, edited)).toBe(false);
  });
});

describe('Q11 — PPTX 트랜잭션 apply도 같은 서명(ExecutionResult)으로 돌아온다(Duet X3)', () => {
  it('begin → 편집(apply) → commit → undo: dirty 전이가 DOCX와 같다', async () => {
    const doc = await openDoc('pptx');
    const run = targetRun(doc);
    const saved = markSaved(doc);

    const tx = await beginTransaction(doc);
    const spec = doc.textRequest(run, 'PPTX 트랜잭션 편집');
    const applied = expectOk(await applyOfficeEdit(doc, tx, spec.functionId, spec.request));
    expect(applied.meta.functionId).toBe('pptx.text.set');
    expect(applied.meta.changedParts.length).toBeGreaterThan(0);
    expect(dirtyAgainst(doc, saved)).toBe(true);

    await doc.execute('pptx.transaction.commit', { transactionId: tx });
    expect(dirtyAgainst(doc, saved)).toBe(true);

    await doc.execute('pptx.history.undo', {});
    expect(doc.contentDigest()).toBe(saved.digest);
    expect(dirtyAgainst(doc, saved)).toBe(false);
  });

  it('PPTX begin → 편집 → abort: 시작 시점으로 돌아가면 "저장됨"이다', async () => {
    const doc = await openDoc('pptx');
    const run = targetRun(doc);
    const saved = markSaved(doc);

    const tx = await beginTransaction(doc);
    const spec = doc.textRequest(run, 'PPTX 되돌릴 편집');
    expectOk(await applyOfficeEdit(doc, tx, spec.functionId, spec.request));
    expect(dirtyAgainst(doc, saved)).toBe(true);

    await doc.execute('pptx.transaction.abort', { transactionId: tx });
    expect(doc.contentDigest()).toBe(saved.digest);
    expect(dirtyAgainst(doc, saved)).toBe(false);
  });
});
