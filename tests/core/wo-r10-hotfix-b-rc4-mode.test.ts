/**
 * WO-R10-HOTFIX-B-RC4-MODE (PO-PKP0026-WO-R10-HOTFIX-B-RC4-MODE-REV00) — 회귀 검증.
 *
 * F3 재검증에서 드러난 경로: 개발자 모드에서 트랜잭션을 연 채 일반 모드로 내려가면 제어가
 * 사라져 저장이 막히고 상태바에 내부 트랜잭션 ID가 남았다. 교정의 두 축을 여기서 고정한다.
 *
 *  1. **엔진 수준** — 트랜잭션 중 편집은 커밋해야 저장본에 남고, 되돌리기(abort)하면 시작
 *     시점으로 돌아간다. 즉 UI 게이트가 요구하는 "명시적 종료"가 실제 데이터 결과와 맞는다
 *     (PPTX·DOCX 각각 커밋/되돌리기 4경로).
 *  2. **화면 수준** — 모드 전환이 게이트를 거치고, 사용자에게 보이는 알림에 내부 트랜잭션 ID를
 *     쓰지 않는다(소스 계약 검사). 실제 클릭 동작은 E2E
 *     `tests/e2e/wo-r10-hotfix-b-rc4-mode.spec.ts`가 맡는다.
 */
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { openOfficeDocument } from '../../apps/workbench/src/lib/office';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../..');
const PPTX = new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/pptx/complex-deck.pptx')));
const DOCX = new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/docx/complex-report.docx')));
/** 내부 트랜잭션 ID 형식 — `packages/core`의 TransactionManager가 만든다. */
const TRANSACTION_ID = /^tx:[0-9a-f]{12}:\d+$/;

type Kind = 'pptx' | 'docx';

async function open(kind: Kind) {
  return kind === 'pptx'
    ? openOfficeDocument(PPTX, 'complex-deck.pptx', 'pptx')
    : openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
}

async function beginTransaction(doc: Awaited<ReturnType<typeof open>>): Promise<string> {
  const begun = await doc.execute(`${doc.kind}.transaction.begin`, {});
  expect(begun.ok).toBe(true);
  const status = begun.value as { transactionId: string };
  // 형식이 바뀌면 이 테스트가 먼저 알려 준다(E2E의 ID 비노출 정규식도 같은 형식을 쓴다).
  expect(status.transactionId).toMatch(TRANSACTION_ID);
  return status.transactionId;
}

async function applyText(
  doc: Awaited<ReturnType<typeof open>>,
  transactionId: string,
  run: ReturnType<Awaited<ReturnType<typeof open>>['runs']>[number],
  text: string,
): Promise<void> {
  const request = doc.textRequest(run, text);
  const applied = await doc.execute(`${doc.kind}.transaction.apply`, {
    transactionId,
    functionId: request.functionId,
    request: request.request,
  });
  expect(applied.ok).toBe(true);
}

async function finish(
  doc: Awaited<ReturnType<typeof open>>,
  transactionId: string,
  commit: boolean,
): Promise<void> {
  const result = await doc.execute(`${doc.kind}.transaction.${commit ? 'commit' : 'abort'}`, {
    transactionId,
  });
  expect(result.ok).toBe(true);
}

/** 트랜잭션 대상 런 — PPTX는 첫 슬라이드 첫 런, DOCX는 표식 런. */
function pickRun(doc: Awaited<ReturnType<typeof open>>, kind: Kind) {
  const runs = doc.runs(0);
  const run = kind === 'pptx' ? runs[0] : runs.find((candidate) => candidate.text === 'REPLACE_ME_DOCX');
  expect(run).toBeDefined();
  return run!;
}

describe.each<Kind>(['pptx', 'docx'])('RC4-MODE — %s 트랜잭션 명시적 종료 뒤 저장', (kind) => {
  it('커밋하면 편집이 저장본에 남고, 다른 런은 그대로다', async () => {
    const doc = await open(kind);
    const run = pickRun(doc, kind);
    const original = run.text;
    const edited = `${kind} 커밋 편집값`;
    const transactionId = await beginTransaction(doc);

    await applyText(doc, transactionId, run, edited);
    await finish(doc, transactionId, true);
    doc.refresh();
    expect(doc.findText(edited).length).toBeGreaterThan(0);

    const reopened = await openOfficeDocument(await doc.export(), `commit-${kind}`, kind);
    const texts = reopened.runs(0).map((candidate) => candidate.text);
    expect(texts).toContain(edited);
    expect(texts).not.toContain(original);
  });

  it('되돌리면 시작 시점으로 돌아가 저장본에 편집이 없다', async () => {
    const doc = await open(kind);
    const run = pickRun(doc, kind);
    const original = run.text;
    const edited = `${kind} 되돌릴 편집값`;
    const transactionId = await beginTransaction(doc);

    await applyText(doc, transactionId, run, edited);
    await finish(doc, transactionId, false);
    doc.refresh();

    const reopened = await openOfficeDocument(await doc.export(), `abort-${kind}`, kind);
    const texts = reopened.runs(0).map((candidate) => candidate.text);
    expect(texts).toContain(original);
    expect(texts).not.toContain(edited);
  });

  it('트랜잭션 ID는 화면 문구가 아니라 내부 식별자다 — 상태에만 있고 알림 문장에 쓰이지 않는다', async () => {
    const app = readFileSync(resolve(repoRoot, 'apps/workbench/src/App.tsx'), 'utf8');
    // 알림·메시지 문자열에 ID를 끼워 넣지 않는다(모드 전환 뒤 상태바에 남던 노출 경로).
    expect(app).not.toMatch(/text:\s*`[^`]*\$\{[^}]*transactionId/);
    expect(app).not.toMatch(/text:\s*`[^`]*\$\{status\.transactionId\}/);
  });
});

describe('RC4-MODE — 전환 게이트가 화면 코드에 배선되어 있다', () => {
  it('모드 토글은 게이트를 거치고, 열린 트랜잭션이면 다이얼로그를 띄운다', () => {
    const app = readFileSync(resolve(repoRoot, 'apps/workbench/src/App.tsx'), 'utf8');
    expect(app).toContain('onToggleMode={requestModeToggle}');
    expect(app).toMatch(/if \(transaction !== null\) \{\s*setModeGate\(\{ error: null \}\);/);
    expect(app).toContain('<TransactionModeDialog');
  });

  it('전환 다이얼로그는 암묵 커밋/폐기 대신 반영·되돌리기·취소 세 선택을 준다', () => {
    const dialog = readFileSync(
      resolve(repoRoot, 'apps/workbench/src/components/TransactionModeDialog.tsx'),
      'utf8',
    );
    expect(dialog).toContain('mode-gate-commit');
    expect(dialog).toContain('mode-gate-abort');
    expect(dialog).toContain('mode-gate-cancel');
    expect(dialog).toContain('저절로 커밋되거나 버려지지 않습니다');
  });
});
