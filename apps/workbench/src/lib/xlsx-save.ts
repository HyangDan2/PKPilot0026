/**
 * XLSX 저장 파이프라인 — WO-UI-0001 REV.00 Phase 1 (P0) 교정 2차.
 *
 * MUSE-QA-FAIL-20261212-001 §4: 수식 입력줄의 미적용 텍스트를 저장 직전에 반영하다 실패하면
 * 저장이 그대로 진행되어, 그 입력이 빠진 파일이 저장되고 Dirty까지 풀렸다. PPTX/DOCX 경로
 * (`saveOfficeNow`의 flush 실패 처리)는 같은 상황에서 저장을 중단하므로 계약이 어긋났다.
 *
 * 이 모듈은 App의 저장 동선을 **부수 효과 없는 순서**로 떼어 낸 것이다. 화면 상태(React)는
 * 훅으로만 건드리고, 판단과 순서는 여기서 한 곳에 고정한다.
 *
 * 계약:
 *  1. 반영하지 못한 입력이 있으면 **내보내기조차 시작하지 않는다.** Dirty·입력줄은 그대로다.
 *  2. Dirty 해제는 ①명령 성공 ②본문 파일 쓰기 확인 ③부가 산출물 쓰기 확인 — 세 조건이 모두
 *     참일 때만 일어난다(§6 관찰: 예전에는 ② 뒤에 풀어, 부가 산출물 실패 시 이미 "저장됨"이었다).
 *  3. 저장이 중단된 모든 경로는 비소멸 배너(`raiseAlert`)와 상태바(`showError`)에 같은 사유를 남긴다.
 */
import type { CommandResult, Workbook } from '@pkpilot0026/xlsx';

import { pendingInputNeedsFlush, shouldClearDirty } from './document-guard';
import type { SaveAttempt } from './document-guard';

/** 반영하지 못한 입력이 있을 때의 사유 — 배너·상태바·Guard 오류가 같은 문장을 쓴다. */
export const FLUSH_FAILED_MESSAGE =
  '적용하지 못한 입력이 있습니다 — 저장하지 않았습니다. 변경사항과 입력은 그대로 남아 있습니다.';

export type FlushOutcome<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly message: string };

/**
 * 저장 직전 flush 1회 — 예외를 **저장 중단 결과**로 옮긴다.
 *
 * 실패하면 호출자는 반드시 저장을 멈춰야 한다. 여기서 성공/실패만 판정하고, 모델·Dirty·입력줄은
 * 호출자가 성공했을 때만 바꾼다(실패 시 아무것도 바뀌지 않는다).
 */
export function flushPendingInput<T>(apply: () => T, describe?: (cause: unknown) => string): FlushOutcome<T> {
  try {
    return { ok: true, value: apply() };
  } catch (cause) {
    const detail = describe === undefined ? defaultCauseText(cause) : describe(cause);
    return { ok: false, message: `${FLUSH_FAILED_MESSAGE} (${detail})` };
  }
}

function defaultCauseText(cause: unknown): string {
  return cause instanceof Error ? cause.message : String(cause);
}

/** 본문 파일은 저장됐지만 부가 산출물을 쓰지 못했을 때의 사유(§6). */
export function companionSaveFailedMessage(
  mainFileName: string,
  failed: readonly string[],
): string {
  return `본문 파일 "${mainFileName}"은 저장했지만 부가 산출물 ${failed.length}건(${failed.join(', ')})을 저장하지 못했습니다 — 변경 표시는 유지합니다. 다시 저장해 주세요.`;
}

/* ── 내보내기 산출물 ──────────────────────────────────────────────── */

/** 엔진·워커 어느 쪽에서 와도 같은 모양이면 된다(구조적 타입). */
export interface XlsxExportArtifact {
  readonly fileName: string;
  readonly bytes: Uint8Array;
  readonly mediaType: string;
}

export interface XlsxExportOutcome {
  readonly result: CommandResult;
  readonly artifacts: readonly XlsxExportArtifact[];
}

/** 저장할 본문 산출물 — `.xlsx`를 우선하고, 없으면 첫 산출물을 쓴다(기존 규칙 그대로). */
export function pickMainArtifact(outcome: XlsxExportOutcome): XlsxExportArtifact | undefined {
  return (
    outcome.artifacts.find((entry) => entry.fileName.toLowerCase().endsWith('.xlsx')) ?? outcome.artifacts[0]
  );
}

/* ── 파이프라인 ───────────────────────────────────────────────────── */

export interface XlsxSaveRequest {
  readonly workbook: Workbook;
  /** 현재 시트 이름. 시트가 없으면 flush 판단을 하지 않는다. */
  readonly sheetName: string | undefined;
  /** 수식 입력줄이 가리키는 셀 주소(`A1`). */
  readonly reference: string;
  /** 수식 입력줄에만 있고 아직 모델에 반영되지 않은 텍스트. */
  readonly pendingText: string | null;
  /** 그 셀의 현재 모델 값 — 입력줄 텍스트와 같으면 flush할 것이 없다. */
  readonly currentCellText: string;
}

export interface XlsxSaveHooks {
  /** 저장 직전 반영을 감사 기록에 남긴다. */
  readonly recordFlushEdit: (label: string) => void;
  /** flush 성공 — 모델에 반영하고 입력줄을 비운다(여기서만 바뀐다). */
  readonly applyFlushedWorkbook: (next: Workbook) => void;
  /** 내보내기(워커 또는 메인 스레드) — App이 고른 경로를 그대로 쓴다. */
  readonly exportWorkbook: (target: Workbook) => Promise<XlsxExportOutcome>;
  /** 플랫폼 어댑터로 바이트를 저장하고 결과를 돌려준다(어댑터 실패는 이미 배너를 띄운다). */
  readonly persist: (bytes: Uint8Array, fileName: string, mediaType: string) => Promise<SaveAttempt>;
  /** 비소멸 배너(SaveAlert) — 요구사항 5. */
  readonly raiseAlert: (message: string) => void;
  /** 상태바 오류 알림(자동 소멸) — 배너와 다른 채널. */
  readonly showError: (message: string) => void;
  /** 상태바 성공 알림. */
  readonly showOk: (message: string) => void;
  readonly submitHistory: (result: CommandResult) => void;
  /** 세 조건이 모두 확인된 뒤에만 호출된다 — Dirty 해제·배너 닫기·내보내기 요약 기록. */
  readonly markSaved: (args: { readonly result: CommandResult; readonly artifact: XlsxExportArtifact }) => void;
  /** 저장 진행 표시(선택). */
  readonly setBusy?: (busy: boolean) => void;
  /** 저장 직전 flush에 쓰는 계약 함수 경로 — 기본 없음(App이 `xlsx.cell.set` 세션 경유로 넘긴다). 실패 주입을 위해 테스트가 바꿔 끼운다. */
  readonly applyCellInput?: XlsxCellInputApplier;
}

export type XlsxCellInputApplier = (
  workbook: Workbook,
  sheetName: string,
  reference: string,
  input: string,
) => { readonly workbook: Workbook } | Promise<{ readonly workbook: Workbook }>;

export async function saveXlsxDocument(request: XlsxSaveRequest, hooks: XlsxSaveHooks): Promise<SaveAttempt> {
  let target = request.workbook;

  // 요구사항 6 — 반영하지 못한 입력이 있으면 저장 자체를 시작하지 않는다(QA_FAIL §4).
  if (
    request.sheetName !== undefined &&
    pendingInputNeedsFlush(request.pendingText, request.currentCellText)
  ) {
    const sheetName = request.sheetName;
    const applyCellInput = hooks.applyCellInput;
    if (applyCellInput === undefined) {
      const message = `${FLUSH_FAILED_MESSAGE} (계약 세션 없음)`;
      hooks.raiseAlert(message);
      hooks.showError(message);
      return { ok: false, reason: 'failed', message };
    }
    hooks.recordFlushEdit(`${sheetName}!${request.reference} 값 변경(저장 전 반영)`);
    let flushedWorkbook: Workbook;
    try {
      flushedWorkbook = (await applyCellInput(request.workbook, sheetName, request.reference, request.pendingText ?? '')).workbook;
    } catch (cause) {
      const message = `${FLUSH_FAILED_MESSAGE} (${defaultCauseText(cause)})`;
      hooks.raiseAlert(message);
      hooks.showError(message);
      return { ok: false, reason: 'failed', message };
    }
    target = flushedWorkbook;
    hooks.applyFlushedWorkbook(target);
  }

  hooks.setBusy?.(true);
  try {
    const outcome = await hooks.exportWorkbook(target);
    hooks.submitHistory(outcome.result);
    if (outcome.result.status !== 'ok') {
      const message = `저장 실패: ${outcome.result.summary} — 변경사항은 그대로 남아 있습니다.`;
      hooks.raiseAlert(message);
      hooks.showError(message);
      return { ok: false, reason: 'failed', message };
    }
    const artifact = pickMainArtifact(outcome);
    if (artifact === undefined) {
      const message = '저장 실패: 저장할 .xlsx 바이트를 만들지 못했습니다 — 변경사항은 그대로 남아 있습니다.';
      hooks.raiseAlert(message);
      hooks.showError(message);
      return { ok: false, reason: 'failed', message };
    }
    const attempt = await hooks.persist(artifact.bytes, artifact.fileName, artifact.mediaType);
    if (!shouldClearDirty(outcome.result.status, attempt)) {
      // 저장이 취소·실패했으므로 Dirty를 풀지 않는다(요구사항 4). 문서도 그대로다.
      hooks.showError(outcome.result.summary);
      return attempt;
    }

    // §6 — 부가 산출물까지 모두 확인한 뒤에만 Dirty를 푼다. 예전에는 본문 저장 직후에 풀어서,
    // 부가 산출물이 실패해도 화면은 "저장됨"이었다.
    const companionFailures: string[] = [];
    for (const extra of outcome.artifacts) {
      if (extra === artifact) continue;
      const extraAttempt = await hooks.persist(extra.bytes, extra.fileName, extra.mediaType);
      if (!extraAttempt.ok) companionFailures.push(extra.fileName);
    }
    if (companionFailures.length > 0) {
      const message = companionSaveFailedMessage(artifact.fileName, companionFailures);
      hooks.raiseAlert(message);
      hooks.showError(message);
      return { ok: false, reason: 'failed', message };
    }

    hooks.markSaved({ result: outcome.result, artifact });
    hooks.showOk(outcome.result.summary);
    return attempt;
  } catch (cause) {
    const message = `저장 실패: ${defaultCauseText(cause)} — 변경사항은 그대로 남아 있습니다.`;
    hooks.raiseAlert(message);
    hooks.showError(message);
    return { ok: false, reason: 'failed', message };
  } finally {
    hooks.setBusy?.(false);
  }
}
