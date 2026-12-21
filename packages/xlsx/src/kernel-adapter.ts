/**
 * XLSX 커널 어댑터 — 계약 연동 경계(REV.01 §5.1 / D-7·D-8)와 모델 재파싱 캐시(D-6 `afterRestore`).
 *
 * R1.1 통합(A `feat/r11-a-contract-engine` `f1385dc` 랜딩 후):
 *  - `OfficeCommand.history?: HistoryOptions` — `label`·`targetRef`·`mergeKey`·`coalesce`·`breakChain`
 *  - `KernelOperation.mutates?: boolean` — 읽기 4함수(`sheet.list`·`sheet.read`·`history.state`·
 *    `transaction.status`)는 연산 쪽에 `mutates:false`를 붙여 스냅샷·digest·validate·save를
 *    생략한다(D-8)
 *  - `DocumentKernel.markSaved(revision?)` — 저장 지점에서 열린 병합 체인 닫기(D-7)
 *  - `DocumentKernel.historySteps()` — 세션 `historySteps()`로 노출
 *  - `HistoryState.undoLabel?/redoLabel?`, `HistoryStep.functionId?/targetRef?/operationCount?`,
 *    `UndoRedoResult.label?/functionId?/targetRef?` — 값이 있을 때만 붙는 선택 필드
 */
import { readWorkbookFromParts } from './browser/reader.js';
import type { HistoryOptions } from '@pkpilot0026/contracts';
import type { DocumentKernel } from '@pkpilot0026/core';
import type { Workbook } from './model.js';

/** 계약 `HistoryOptions` 별칭 — B 어댑터가 참조하던 이름 유지. */
export type XlsxHistoryOptions = HistoryOptions;

/** `DocumentKernel.execute` 옵션 중 B가 넘기는 필드 — 계약 코어의 `KernelExecuteOptions`와 같은 모양. */
export interface XlsxKernelExecuteOptions {
  readonly expectedRevision?: string;
  readonly recordHistory?: boolean;
  readonly history?: HistoryOptions;
}

/** 저장 경계 표면(D-7) — `DocumentKernel.markSaved`가 R1.1에서 랜딩했다. */
export interface XlsxKernelSaveSurface {
  markSaved?(revision?: string): void;
}

export type XlsxKernelWithR11 = DocumentKernel & XlsxKernelSaveSurface;

/** 변경이 없는 읽기 함수 — `mutates:false`로 스냅샷·digest·validate·save를 생략할 대상(D-8). */
export const XLSX_READ_ONLY_FUNCTIONS: ReadonlySet<string> = new Set([
  'xlsx.sheet.list',
  'xlsx.sheet.read',
  'xlsx.history.state',
  'xlsx.transaction.status',
]);

/**
 * Undo 단위를 스스로 관리하는 함수 — 커널이 개별 Undo 지점을 만들면 안 된다.
 * 트랜잭션은 커밋에서, 배치는 실행 끝에서, Undo/Redo는 스택 자체가 단위다(PPTX·DOCX와 동일).
 */
export const XLSX_NO_SELF_HISTORY: ReadonlySet<string> = new Set([
  'xlsx.transaction.begin',
  'xlsx.transaction.apply',
  'xlsx.transaction.commit',
  'xlsx.transaction.abort',
  'xlsx.batch.execute',
  'xlsx.history.undo',
  'xlsx.history.redo',
]);

/** 명령 하나의 커널 실행 옵션을 만든다. 읽기 여부는 연산의 `mutates:false`가 결정한다(D-8). */
export function xlsxExecuteOptions(input: {
  readonly functionId: string;
  readonly expectedRevision?: string;
  readonly history?: HistoryOptions;
  readonly recordHistory?: boolean;
}): XlsxKernelExecuteOptions {
  const recordHistory = input.recordHistory ?? !XLSX_NO_SELF_HISTORY.has(input.functionId);
  return {
    ...(input.expectedRevision === undefined ? {} : { expectedRevision: input.expectedRevision }),
    recordHistory,
    ...(input.history === undefined ? {} : { history: input.history }),
  };
}

/** A의 `DocumentKernel.markSaved`가 있으면 호출한다(없으면 false — 가짜 대체 없음). */
export function markXlsxKernelSaved(kernel: XlsxKernelWithR11, revision?: string): boolean {
  if (typeof kernel.markSaved !== 'function') return false;
  kernel.markSaved(revision);
  return true;
}

/**
 * 모델 캐시 — `DocumentKernel.restore()` 뒤 파트 맵에서 모델을 다시 만든다(D-6).
 *
 * `restoreFromParts`는 파싱 결과를 지역 변수로 먼저 만들어 **성공했을 때만** 교체한다.
 * 실패해도 예외를 밖으로 던지지 않는다(커널 `restore()`는 `afterRestore`의 예외를 잡지 않으므로
 * undo/redo/abort 밖으로 새면 안 된다). 대신 `stale=true`를 세우고, 세션은 다음 함수 실행
 * 시작에서 `INVALID_PACKAGE` 구조화 실패를 돌려준다.
 */
export class XlsxModelCache {
  #workbook: Workbook;
  #stale = false;

  constructor(initial: Workbook) {
    this.#workbook = initial;
  }

  get current(): Workbook {
    return this.#workbook;
  }

  /** 스냅샷 복원 뒤 재파싱이 실패해 모델이 현재 파트와 어긋난 상태인가. */
  get stale(): boolean {
    return this.#stale;
  }

  /** 정상 편집 경로 — 이미 계산한 다음 모델로 교체한다. */
  replace(workbook: Workbook): void {
    this.#workbook = workbook;
    this.#stale = false;
  }

  /**
   * 커널 백엔드 `afterRestore` 훅. `pkg.reindex()` 뒤 ZIP 재압축 없이 파트에서 바로 파싱한다.
   * 반환값은 재파싱 성공 여부며, 실패는 예외 대신 `stale` 플래그로 남긴다.
   */
  restoreFromParts(parts: ReadonlyMap<string, Uint8Array>, mainPart: string, reindex: () => void): boolean {
    reindex();
    try {
      const parsed = readWorkbookFromParts(parts, mainPart);
      this.#workbook = parsed;
      this.#stale = false;
      return true;
    } catch {
      this.#stale = true;
      return false;
    }
  }
}
