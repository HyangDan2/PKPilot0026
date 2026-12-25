/**
 * 엔진 편집 실행 — 트랜잭션이 열려 있으면 `*.transaction.apply`로 스테이징한다.
 *
 * `*.transaction.apply`의 반환값(`TransactionApplyValue`)은 계약 `ExecutionResult`가 아니라
 * **안쪽 함수의 값**(`result`)과 바뀐 파트·리비전을 담은 래퍼다. 이전 구현은 래퍼를
 * `ExecutionResult`처럼 읽어(`nested.ok`) 실제 편집이 성공했는데도 결과를 실패처럼 돌려주었고,
 * 호출부가 `result.error.code`를 읽다 예외를 던져 **저장 배지(dirty) 갱신이 빠졌다**(R1.1 Q11/D3).
 * 여기서 래퍼를 정확히 `ExecutionResult`로 복원한다.
 */
import type { ExecutionResult, ExecutionMeta, HistoryOptions } from '@pkpilot0026/contracts';

import type { OfficeDocument } from './office';

/** 편집을 실행할 문서 세션 — PPTX·DOCX 화면 문서와 XLSX 세션이 함께 쓴다. */
export interface EditSession extends Pick<OfficeDocument, 'revision' | 'execute'> {
  readonly kind: OfficeDocument['kind'] | 'xlsx';
}

/** 워크벤치 편집 op 하나 — App의 `runOfficeOps`가 히스토리 힌트와 함께 실행한다. */
export interface OfficeOp {
  readonly functionId: string;
  readonly request: unknown;
  readonly label: string;
  readonly targetRef?: string;
  readonly mergeKey?: string;
}

export interface OfficeOpsOutcome {
  readonly ok: boolean;
  readonly results: readonly ExecutionResult<unknown>[];
  readonly error?: { readonly code: string; readonly message: string; readonly label?: string };
  /** 성공한 편집 전체의 변경 파트 — 트랜잭션 커밋 경로에서는 커밋 결과의 값을 싣는다. */
  readonly changedParts?: readonly string[];
  /** 성공한 편집 뒤 리비전. */
  readonly revisionAfter?: string;
}

export type RunOfficeOps = (ops: readonly OfficeOp[]) => Promise<OfficeOpsOutcome>;

/** op 하나에 실을 선택 히스토리 힌트 — 라벨·대상 ref·병합 키(경계면 `breakChain`). */
export function historyOptionsFor(op: OfficeOp, breakChain = false): HistoryOptions {
  return {
    label: op.label,
    ...(op.targetRef === undefined ? {} : { targetRef: op.targetRef }),
    ...(op.mergeKey === undefined ? {} : { mergeKey: op.mergeKey, coalesce: true }),
    ...(breakChain ? { breakChain: true } : {}),
  };
}

export interface RunOfficeOpsRequest {
  /** 개발자 모드 트랜잭션이 열려 있으면 그 id — op들은 그 트랜잭션에 스테이징만 한다(커밋은 UI). */
  readonly stagedTransactionId?: string | null;
  /** 편집 세션 경계 — 다음 편집(또는 트랜잭션 커밋)의 Undo 병합 체인을 끊는다(D-7). */
  readonly breakChain?: boolean;
}

/**
 * R1.2 m-8 — E2E 실패 주입 전용 테스트 훅은 **개발 서버(`import.meta.env.DEV`) 한정**이다.
 *
 * 훅 구현은 `./office-test-hooks`로 분리해 두고, 프로덕션 빌드에서는 `import.meta.env.DEV`가
 * `false`로 치환되며 이 분기와 동적 import가 함께 정적 제거된다 — 프로덕션 번들·빌드 산출물에
 * 훅 모듈이 포함되지 않는다(dist grep 0건, JS·소스맵 포함).
 *
 * Duet 감사 4항목 요약(상세는 `./office-test-hooks.ts`):
 * 1. 도달 가능성 — 프로덕션 산출물에는 모듈 자체가 없어 도달 불가(DEV 서버 한정).
 * 2. 미설정 경로 무변경 — 훅이 없으면 `requestedOps`를 그대로 돌려준다(제품 동작 변경 0).
 * 3. 전역 오염 없음 — 기존 전역을 읽기만 하고, 미설정 시 새 전역을 만들지 않는다.
 * 4. 신뢰 경계 — DEV 서버 한정, 외부 입력(파일·네트워크)으로 설정 불가, 엔진 검증 경계 불변.
 */
async function applyTestHooks(ops: readonly OfficeOp[]): Promise<readonly OfficeOp[]> {
  if (!import.meta.env.DEV) return ops;
  const { applyOfficeTestHooks } = await import('./office-test-hooks');
  return applyOfficeTestHooks(ops);
}

function errorOf(cause: unknown): string {
  return cause instanceof Error ? cause.message : String(cause);
}

/**
 * R1.1 M-3 — 편집 op 목록을 **한 동작 = 한 Undo 단계**로 실행한다.
 *
 * - 열린 개발자 트랜잭션이 있으면(`stagedTransactionId`) 기존처럼 op별 `*.transaction.apply`로
 *   스테이징한다(커밋은 UI가 하고 그때 한 Undo 단위가 된다).
 * - 단일 op(순수 Enter split 1회 · 선두 Backspace merge 1회 · blur text.edit 1회)는 엔진 명령
 *   1회 직접 실행 = Undo 1단계.
 * - 복수 op(예: 텍스트 수정 직후 Enter → `pptx.text.edit` + `pptx.paragraph.split`)는 엔진
 *   트랜잭션(`*.transaction.begin → apply×N → commit|abort`)으로 원자 실행한다.
 *   중간 apply가 실패하면 `abort`로 시작 스냅샷(파트·리비전·바이트)을 되돌려 **문서 무변경**을
 *   보장하고, 성공하면 `commit`이 변경 전체를 하나의 Undo 단위로 기록한다.
 *
 * `pptx.batch.execute`를 쓰지 않는 이유: 엔진 `batchKeys()`가 같은 슬라이드/도형 대상 복수 op에
 * `slide:${slideIndex}`·`shape:…`·`part:…` 키를 부여해(`packages/pptx/src/document.ts` `batchKeys`) 항상
 * `BATCH_CONFLICT`로 거부한다 — 원자성·단일 Undo는 계약의 트랜잭션이 보장한다.
 */
export async function runOfficeOpsWithDocument(
  doc: EditSession,
  requestedOps: readonly OfficeOp[],
  request: RunOfficeOpsRequest = {},
): Promise<OfficeOpsOutcome> {
  // 테스트 훅 미설정(또는 프로덕션 빌드) 시 requestedOps 그대로 — 프로덕션 동작 변화 없음.
  const ops = await applyTestHooks(requestedOps);
  if (ops.length === 0) {
    return { ok: true, results: [], changedParts: [], revisionAfter: doc.revision() };
  }
  const stagedTransactionId = request.stagedTransactionId ?? null;
  const breakChain = request.breakChain === true;

  // (1) 개발자 트랜잭션이 열려 있으면 기존처럼 op별 apply로 스테이징한다.
  if (stagedTransactionId !== null) {
    const results: ExecutionResult<unknown>[] = [];
    let changedParts: string[] = [];
    let revisionAfter = doc.revision();
    for (const op of ops) {
      try {
        const result = await applyOfficeEdit(doc, stagedTransactionId, op.functionId, op.request);
        results.push(result);
        if (!result.ok) {
          return {
            ok: false,
            results,
            error: { code: result.error.code, message: `${result.error.code} — ${result.error.message}`, label: op.label },
          };
        }
        changedParts = [...result.meta.changedParts];
        revisionAfter = result.meta.revisionAfter;
      } catch (cause) {
        const message = errorOf(cause);
        return { ok: false, results, error: { code: 'ERROR', message, label: op.label } };
      }
    }
    return { ok: true, results, changedParts, revisionAfter };
  }

  // (2) 단일 op — 엔진 명령 1회 직접 실행 = Undo 1단계.
  if (ops.length === 1) {
    const op = ops[0]!;
    try {
      const result = await applyOfficeEdit(doc, null, op.functionId, op.request, historyOptionsFor(op, breakChain));
      if (!result.ok) {
        return {
          ok: false,
          results: [result],
          error: { code: result.error.code, message: `${result.error.code} — ${result.error.message}`, label: op.label },
        };
      }
      return {
        ok: true,
        results: [result],
        changedParts: result.meta.changedParts,
        revisionAfter: result.meta.revisionAfter,
      };
    } catch (cause) {
      return { ok: false, results: [], error: { code: 'ERROR', message: errorOf(cause), label: op.label } };
    }
  }

  // (3) 복수 op — 엔진 트랜잭션으로 원자 실행(all-or-nothing · 한 동작 = Undo 1단계).
  const begin = await doc.execute(`${doc.kind}.transaction.begin`, {});
  if (!begin.ok) {
    return {
      ok: false,
      results: [],
      error: { code: begin.error.code, message: `${begin.error.code} — ${begin.error.message}`, label: '편집' },
    };
  }
  const transactionId = (begin.value as { readonly transactionId?: string }).transactionId ?? '';
  if (transactionId === '') {
    return { ok: false, results: [], error: { code: 'ERROR', message: '트랜잭션 id를 받지 못했습니다.', label: '편집' } };
  }

  const abort = async (): Promise<void> => {
    try {
      await doc.execute(`${doc.kind}.transaction.abort`, { transactionId });
    } catch {
      // abort 자체의 실패는 원래 오류를 덮지 않는다 — 아래에서 오류를 그대로 보고한다.
    }
  };

  const results: ExecutionResult<unknown>[] = [];
  for (const op of ops) {
    try {
      const result = await applyOfficeEdit(doc, transactionId, op.functionId, op.request);
      results.push(result);
      if (!result.ok) {
        // 중간 실패 — 앞 op까지 전부 스테이징과 함께 되돌린다(문서 무변경).
        await abort();
        return {
          ok: false,
          results,
          error: { code: result.error.code, message: `${result.error.code} — ${result.error.message}`, label: op.label },
        };
      }
    } catch (cause) {
      await abort();
      return { ok: false, results, error: { code: 'ERROR', message: errorOf(cause), label: op.label } };
    }
  }

  const last = ops[ops.length - 1]!;
  const commit = await doc.execute(`${doc.kind}.transaction.commit`, { transactionId }, historyOptionsFor(last, breakChain));
  if (!commit.ok) {
    await abort();
    return {
      ok: false,
      results,
      error: { code: commit.error.code, message: `${commit.error.code} — ${commit.error.message}`, label: last.label },
    };
  }
  const value = (commit.value ?? {}) as { readonly changedParts?: readonly string[]; readonly revisionAfter?: string };
  return {
    ok: true,
    results,
    changedParts: value.changedParts ?? results[results.length - 1]?.meta.changedParts ?? [],
    revisionAfter: value.revisionAfter ?? results[results.length - 1]?.meta.revisionAfter ?? doc.revision(),
  };
}

/** `*.transaction.apply` 계약 반환값(pptx·docx `TransactionApplyValue`와 같은 모양). */
export interface TransactionApplyValue {
  readonly transactionId?: string;
  readonly operationId?: string;
  readonly functionId?: string;
  readonly result?: unknown;
  readonly changedParts?: readonly string[];
  readonly revision?: string;
}

export async function applyOfficeEdit(
  doc: EditSession,
  transactionId: string | null,
  functionId: string,
  request: unknown,
  history?: HistoryOptions,
): Promise<ExecutionResult<unknown>> {
  if (transactionId === null) return doc.execute(functionId, request, history);

  const applied = await doc.execute(`${doc.kind}.transaction.apply`, { transactionId, functionId, request });
  if (!applied.ok) {
    return { ...applied, meta: { ...applied.meta, functionId } };
  }
  const value = (applied.value ?? {}) as TransactionApplyValue;
  const meta: ExecutionMeta = {
    ...applied.meta,
    functionId,
    revisionAfter: value.revision ?? applied.meta.revisionAfter,
    changedParts: [...(value.changedParts ?? applied.meta.changedParts)],
  };
  return { ok: true, value: value.result, meta };
}
