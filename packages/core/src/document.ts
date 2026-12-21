/**
 * Document Contract 실행 커널 — WO-0001A A101.
 *
 * 계약(`@pkpilot0026/contracts`)의 `DocumentOperation`을 **실행 가능한 형태**로 옮긴
 * 공용 커널이다. 포맷 어댑터(pptx·docx·xlsx)는 도메인 로직만 쓰고, 아래 규칙은 전부
 * 이 커널이 강제한다:
 *
 *  1. 쓰기 **전에** 입력 JSON Schema 검증 → 위반은 `INVALID_REQUEST`, 파트 무변경 (CC-02)
 *  2. `expectedRevision` 낙관적 잠금 → 다르면 `STALE_REVISION`, 파트 무변경
 *  3. 실행 전 파트 스냅샷. 예외·구조 검증 실패 시 **스냅샷 복원** (CC-06)
 *  4. 쓰기 후 파트 다이제스트 diff → `meta.changedParts`는 **이 호출이** 바꾼 파트 (CC-03)
 *  5. 리비전은 내보낸 바이트의 콘텐츠 주소 (CC-05)
 *  6. 변경이 없으면 `export()`는 원본 바이트 그대로 (No-op 보존)
 *  7. 실패는 성공으로 바꾸지 않는다 — 구조화 `OperationError`만 돌려준다
 *
 * 백엔드는 `Map<partName, Uint8Array>` 하나와 `save()`·`validate()`뿐이다. OPC도 ZIP도
 * 모르므로 Node·브라우저·Web Worker에서 같은 코드가 돈다.
 */

import {
  DEFAULT_EXECUTION_LIMITS,
  isErrorCode,
  type DocumentFormat,
  type DocumentIdentity,
  type DocumentRevision,
  type ErrorCode,
  type ExecutionContext,
  type ExecutionLimits,
  type ExecutionMeta,
  type ExecutionResult,
  type HistoryOptions,
  type HistoryState,
  type HistoryStep,
  type JsonSchema,
  type OperationError,
  type PartStore,
  type SchemaValidationResult,
  type UndoRedoResult,
  type UnsupportedFeatureReport,
} from '@pkpilot0026/contracts';

import { failResult, metaFor, operationError } from './result.js';
import { identityFor, revisionOf } from './revision.js';
import { monotonicMs } from './runtime.js';
import { validateSchema } from './schema-validator.js';
import { revisionId, sha256Hex } from './sha256.js';

/** 커널이 요구하는 최소 백엔드. `OoxmlPackage`가 그대로 만족한다. */
export interface DocumentBackend {
  readonly parts: Map<string, Uint8Array>;
  save(): Uint8Array;
  validate(): { ok: boolean; errors: string[] };
  /** 스냅샷 복원 뒤 어댑터 인덱스(관계·콘텐츠 타입 캐시)를 다시 읽는다. */
  afterRestore?: () => void;
}

/** 파트 다이제스트 — 변경 파트 계산의 단일 기준. */
export interface PartDigest {
  partName: string;
  bytes: number;
  sha256: string;
}

export function digestParts(parts: Map<string, Uint8Array>): PartDigest[] {
  return [...parts.entries()]
    .map(([partName, data]) => ({ partName, bytes: data.length, sha256: sha256Hex(data) }))
    .sort(comparePartDigest);
}

function comparePartDigest(a: PartDigest, b: PartDigest): number {
  return a.partName < b.partName ? -1 : a.partName > b.partName ? 1 : 0;
}

/**
 * 이전 파트 다이제스트 재사용 — 파트 버퍼는 불변(변경 시 새 `Uint8Array`로 교체)이므로,
 * 같은 이름·같은 버퍼 객체면 SHA-256을 다시 계산하지 않는다.
 *
 * 쓰기 한 번마다 전 파트를 두 번 해시하던 비용을 줄인다(D-8): 바뀐 파트만 해시하고
 * 나머지는 직전 스냅샷의 다이제스트를 그대로 쓴다. 바뀐 `Uint8Array`는 새 객체이므로
 * 내용이 같아도 해시해 `sha256`으로 판정한다(참조만으로 변경을 단정하지 않는다).
 */
function digestPartsReusing(
  previous: readonly PartDigest[],
  previousParts: ReadonlyMap<string, Uint8Array>,
  parts: Map<string, Uint8Array>,
): PartDigest[] {
  const known = new Map(previous.map((record) => [record.partName, record]));
  const out: PartDigest[] = [];
  for (const [partName, data] of parts) {
    const record = known.get(partName);
    if (record !== undefined && previousParts.get(partName) === data) out.push(record);
    else out.push({ partName, bytes: data.length, sha256: sha256Hex(data) });
  }
  return out.sort(comparePartDigest);
}

export interface PartDigestDiff {
  added: string[];
  removed: string[];
  changed: string[];
  unchanged: string[];
  identical: boolean;
}

export function diffPartDigests(before: readonly PartDigest[], after: readonly PartDigest[]): PartDigestDiff {
  const a = new Map(before.map((record) => [record.partName, record]));
  const b = new Map(after.map((record) => [record.partName, record]));
  const added = [...b.keys()].filter((name) => !a.has(name));
  const removed = [...a.keys()].filter((name) => !b.has(name));
  const changed: string[] = [];
  const unchanged: string[] = [];
  for (const [name, record] of a) {
    const other = b.get(name);
    if (!other) continue;
    if (other.sha256 === record.sha256) unchanged.push(name);
    else changed.push(name);
  }
  return {
    added,
    removed,
    changed,
    unchanged,
    identical: added.length === 0 && removed.length === 0 && changed.length === 0,
  };
}

/** 커널이 메타·실패 봉투를 만들 때 필요한 함수 정보만. */
export interface OperationMetaSource {
  functionId: string;
  functionVersion: string;
  unsupported?: () => UnsupportedFeatureReport[];
}

/** 커널이 실행하는 단일 계약 함수. */
export interface KernelOperation<Req, Res> extends OperationMetaSource {
  functionId: string;
  functionVersion: string;
  /**
   * 문서를 바꾸는 함수인가(기본 true). `false`인 읽기 함수는 스냅샷·digest·validate·save를
   * 생략한다(D-8, additive) — 기존 함수는 값을 두지 않으므로 동작이 변하지 않는다.
   */
  mutates?: boolean;
  /** 쓰기 전 검증 스키마. */
  inputSchema?: JsonSchema;
  /**
   * 스키마로 표현할 수 없는 의미 검증(예: 두 로케이터 필드의 동시 지정 금지).
   * 위반은 `INVALID_REQUEST`다.
   */
  checkRequest?: (request: unknown) => SchemaValidationResult;
  /** 이 호출의 성공 응답에 실을 미지원 기능 보고. */
  unsupported?: () => UnsupportedFeatureReport[];
  /**
   * 카탈로그가 선언한 입력 스키마 id (WO-0005A A502/A504).
   * 엔진이 실제로 검증에 쓰는 스키마와 카탈로그의 id를 같은 자리에서 묶는다.
   */
  schemaId?: string;
  /** 도메인 실행. 실패는 `code`를 가진 예외를 던진다(예: `PackageError`). */
  run: (request: Req, context: ExecutionContext) => Res;
}

export interface KernelSnapshot {
  parts: Map<string, Uint8Array>;
  revision: DocumentRevision;
  bytes: Uint8Array;
}

/** 히스토리 단위에 붙는 선택 메타데이터(R1.1). 없으면 v1.0.0 모양 그대로다. */
export interface HistoryEntryMeta {
  label?: string;
  functionId?: string;
  targetRef?: string;
  operationCount?: number;
}

interface UndoEntry {
  snapshot: KernelSnapshot;
  meta?: HistoryEntryMeta;
  mergeKey?: string;
}

interface RedoEntry {
  snapshot: KernelSnapshot;
  meta?: HistoryEntryMeta;
}

export interface KernelExecuteOptions {
  expectedRevision?: string;
  recordHistory?: boolean;
  /** R1.1 선택 히스토리 힌트(라벨·병합 키·대상 ref·체인 끊기). */
  history?: HistoryOptions;
}

export interface KernelOptions {
  format: DocumentFormat;
  backend: DocumentBackend;
  /** 연 시점의 패키지 바이트(원본 보존 기준). */
  bytes: Uint8Array;
  identity?: DocumentIdentity;
  limits?: ExecutionLimits;
  /** 어댑터가 주는 미지원 기능 보고(문서 상태에 의존). */
  unsupported?: () => UnsupportedFeatureReport[];
}

/** 코드가 붙은 예외를 계약 오류로 해석한다. 없는 코드는 `INTERNAL`. */
export function asOperationError(error: unknown, fallback: ErrorCode = 'INTERNAL'): OperationError {
  const candidate = error as {
    code?: unknown;
    message?: unknown;
    partName?: unknown;
    object?: OperationError['object'];
    details?: Record<string, unknown>;
    recoverable?: unknown;
  };
  const code = typeof candidate?.code === 'string' && isErrorCode(candidate.code) ? candidate.code : fallback;
  const message =
    typeof candidate?.message === 'string' && candidate.message.length > 0
      ? candidate.message
      : error instanceof Error
        ? error.message
        : String(error);
  const extras: Parameters<typeof operationError>[2] = {};
  if (typeof candidate?.partName === 'string') extras.partName = candidate.partName;
  if (candidate?.object) extras.object = candidate.object;
  if (candidate?.details) extras.details = candidate.details;
  if (typeof candidate?.recoverable === 'boolean') extras.recoverable = candidate.recoverable;
  return operationError(code, message, extras);
}

/**
 * 문서 하나의 실행 커널. `DocumentSession` 구현체(어댑터)가 하나씩 소유한다.
 *
 * 동기 실행인 이유: 엔진은 항상 `Uint8Array` 하나를 메모리에 올려놓고 동작한다
 * (local-first, 파일 시스템 비의존). 비동기 표면은 어댑터가 `await`로 감싼다.
 */
export class DocumentKernel {
  readonly format: DocumentFormat;
  readonly identity: DocumentIdentity;
  readonly limits: ExecutionLimits;

  private readonly backend: DocumentBackend;
  private readonly baselineBytes: Uint8Array;
  private readonly baselineDigests: PartDigest[];
  private readonly unsupported: () => UnsupportedFeatureReport[];
  private currentBytes: Uint8Array;
  private currentRevision: DocumentRevision;
  /** Undo/Redo 스택 — 커밋된 상태만 담는다(스테이징은 트랜잭션이 관리). */
  private readonly undoStack: UndoEntry[] = [];
  private readonly redoStack: RedoEntry[] = [];
  /** 열린 병합 체인 — 지금 마지막 Undo 단위를 갱신해도 되는 상태인가. */
  private openChain: { functionId: string; mergeKey: string; targetRef: string | undefined; undoIndex: number } | null = null;
  /** 마지막 저장 지점 리비전 — dirty 판정의 단일 기준은 호출자 `revision === savedRevision`이다. */
  private savedRevision: string | null = null;
  private static readonly HISTORY_LIMIT = 100;

  constructor(options: KernelOptions) {
    this.format = options.format;
    this.backend = options.backend;
    this.baselineBytes = options.bytes;
    this.currentBytes = options.bytes;
    this.limits = options.limits ?? DEFAULT_EXECUTION_LIMITS;
    this.identity =
      options.identity ??
      identityFor(options.format, options.bytes, { documentId: undefined });
    this.currentRevision = revisionOf(options.bytes);
    this.baselineDigests = digestParts(this.backend.parts);
    this.unsupported = options.unsupported ?? (() => []);
  }

  get revision(): DocumentRevision {
    return this.currentRevision;
  }

  get bytes(): Uint8Array {
    return this.currentBytes;
  }

  /** 계약 `ExecutionContext` — 어댑터가 하위 계층에 넘기는 문맥. */
  context(parts?: PartStore): ExecutionContext {
    return {
      document: this.identity,
      revision: this.currentRevision,
      parts: parts ?? memoryPartStore(this.backend.parts),
      limits: this.limits,
      format: this.format,
    };
  }

  /** 현재 파트 상태(다이제스트). */
  parts(): PartDigest[] {
    return digestParts(this.backend.parts);
  }

  /** 연 시점 대비 바뀐 파트(추가·삭제 포함). */
  changedSinceOpen(): string[] {
    const diff = diffPartDigests(this.baselineDigests, this.parts());
    return [...diff.added, ...diff.removed, ...diff.changed].sort();
  }

  hasChanges(): boolean {
    return this.changedSinceOpen().length > 0;
  }

  snapshot(): KernelSnapshot {
    return {
      parts: new Map(this.backend.parts),
      revision: this.currentRevision,
      bytes: this.currentBytes,
    };
  }

  restore(snapshot: KernelSnapshot): void {
    this.backend.parts.clear();
    for (const [name, data] of snapshot.parts) this.backend.parts.set(name, data);
    this.currentRevision = snapshot.revision;
    this.currentBytes = snapshot.bytes;
    this.backend.afterRestore?.();
  }

  /* ------------------------------------------------------------------ */
  /* History — Undo / Redo (WO-0003A A306)                              */
  /* ------------------------------------------------------------------ */

  /**
   * 커밋된 상태를 Undo 스택에 넣는다. 트랜잭션·배치가 변경 전체를 한 단위로 묶을 때
   * 직접 호출한다(`recordHistory: false`로 실행한 명령들은 스스로 기록하지 않는다).
   *
   * R1.1: 선택 `meta`(라벨·functionId·targetRef·operationCount)를 넘기면 그 단위에 메타가 붙는다.
   * 이 호출은 항상 **닫힌 단위**로 기록하며 열린 병합 체인을 끊는다.
   */
  recordUndoPoint(snapshot: KernelSnapshot, meta?: HistoryOptions | HistoryEntryMeta): void {
    this.closeMergeChain();
    const entryMeta = meta ? historyEntryMetaOf(meta) : undefined;
    this.undoStack.push(entryMeta ? { snapshot, meta: entryMeta } : { snapshot });
    this.trimHistory();
    this.redoStack.length = 0;
  }

  /** 열린 병합 체인을 끊는다(트랜잭션 시작·배치 실행·저장 지점 알림). */
  closeMergeChain(): void {
    this.openChain = null;
  }

  /**
   * 저장 지점 알림(R1.1, 선택 코어 API) — 새 Undo 단위를 만들지 않고 열린 병합 체인만 닫는다.
   * 저장 후 첫 타이핑이 저장 전 단위와 병합되지 않게 한다(Q11 방지).
   */
  markSaved(revision?: string): void {
    this.savedRevision = revision ?? this.currentRevision.revision;
    this.closeMergeChain();
  }

  /** 마지막 `markSaved`/`exportBytes` 호출 시점의 리비전(참고용 — dirty 판정 기준은 호출자 몫). */
  get lastSavedRevision(): string | null {
    return this.savedRevision;
  }

  private trimHistory(): void {
    if (this.undoStack.length <= DocumentKernel.HISTORY_LIMIT) return;
    const overflow = this.undoStack.length - DocumentKernel.HISTORY_LIMIT;
    this.undoStack.splice(0, overflow);
    if (this.openChain) {
      this.openChain.undoIndex -= overflow;
      if (this.openChain.undoIndex < 0) this.closeMergeChain();
    }
  }

  historyState(): HistoryState {
    const undoTop = this.undoStack[this.undoStack.length - 1];
    const redoTop = this.redoStack[this.redoStack.length - 1];
    return {
      canUndo: this.undoStack.length > 0,
      canRedo: this.redoStack.length > 0,
      undoDepth: this.undoStack.length,
      redoDepth: this.redoStack.length,
      revision: this.currentRevision.revision,
      ...(undoTop?.meta?.label !== undefined ? { undoLabel: undoTop.meta.label } : {}),
      ...(redoTop?.meta?.label !== undefined ? { redoLabel: redoTop.meta.label } : {}),
    };
  }

  /** 열었을 때부터 지금까지 상태의 리비전 계보(오래된 것 → 최신). */
  historySteps(): HistoryStep[] {
    const steps: HistoryStep[] = this.undoStack.map((entry, index) => {
      // 스택 항목 k의 메타는 "그 항목 직후의 상태를 만든 명령"의 것이다 — step k+1에 싣는다.
      const meta = index > 0 ? this.undoStack[index - 1]?.meta : undefined;
      return {
        step: index,
        revision: entry.snapshot.revision.revision,
        bytes: entry.snapshot.bytes.length,
        ...(meta ? stepMetaOf(meta) : {}),
      };
    });
    const lastMeta = this.undoStack[this.undoStack.length - 1]?.meta;
    steps.push({
      step: steps.length,
      revision: this.currentRevision.revision,
      bytes: this.currentBytes.length,
      ...(lastMeta ? stepMetaOf(lastMeta) : {}),
    });
    return steps;
  }

  undo(): UndoRedoResult {
    // 종료 조건 #6 — undo/redo 호출(성공·실패 무관)은 병합 체인을 끊는다.
    this.closeMergeChain();
    const target = this.undoStack.pop();
    if (!target) {
      return {
        ok: false,
        direction: 'undo',
        revisionBefore: this.currentRevision.revision,
        revisionAfter: this.currentRevision.revision,
        changedParts: [],
        history: this.historyState(),
        error: { code: 'INVALID_REQUEST', message: '되돌릴 변경이 없다' },
      };
    }
    const revisionBefore = this.currentRevision.revision;
    const beforeSnapshot = this.snapshot();
    const digestsBefore = digestParts(beforeSnapshot.parts);
    this.redoStack.push({ snapshot: beforeSnapshot, ...(target.meta ? { meta: target.meta } : {}) });
    this.restore(target.snapshot);
    const diff = diffPartDigests(digestsBefore, digestPartsReusing(digestsBefore, beforeSnapshot.parts, this.backend.parts));
    const base: UndoRedoResult = {
      ok: true,
      direction: 'undo',
      revisionBefore,
      revisionAfter: this.currentRevision.revision,
      changedParts: [...diff.added, ...diff.removed, ...diff.changed].sort(),
      history: this.historyState(),
    };
    return target.meta ? withUndoMeta(base, target.meta) : base;
  }

  redo(): UndoRedoResult {
    // 종료 조건 #6 — 성공·실패 무관.
    this.closeMergeChain();
    const target = this.redoStack.pop();
    if (!target) {
      return {
        ok: false,
        direction: 'redo',
        revisionBefore: this.currentRevision.revision,
        revisionAfter: this.currentRevision.revision,
        changedParts: [],
        history: this.historyState(),
        error: { code: 'INVALID_REQUEST', message: '다시 할 변경이 없다' },
      };
    }
    const revisionBefore = this.currentRevision.revision;
    const beforeSnapshot = this.snapshot();
    const digestsBefore = digestParts(beforeSnapshot.parts);
    this.undoStack.push({ snapshot: beforeSnapshot, ...(target.meta ? { meta: target.meta } : {}) });
    this.restore(target.snapshot);
    const diff = diffPartDigests(digestsBefore, digestPartsReusing(digestsBefore, beforeSnapshot.parts, this.backend.parts));
    const base: UndoRedoResult = {
      ok: true,
      direction: 'redo',
      revisionBefore,
      revisionAfter: this.currentRevision.revision,
      changedParts: [...diff.added, ...diff.removed, ...diff.changed].sort(),
      history: this.historyState(),
    };
    return target.meta ? withUndoMeta(base, target.meta) : base;
  }

  /** 연 시점의 리비전(step 0). */
  get initialRevision(): string {
    return revisionId(this.baselineBytes);
  }

  /** 변경이 없으면 원본 바이트를 그대로 돌려준다(No-op 보존). */
  exportBytes(): Uint8Array {
    // 종료 조건 #1 — 저장 지점(export 경유 포함)은 열린 병합 체인을 닫는다(Q11 방지).
    this.closeMergeChain();
    return this.hasChanges() ? this.currentBytes : this.baselineBytes;
  }

  /**
   * 계약 함수 하나를 실행한다. 성공·실패 모두 `ExecutionResult`이며, 실패 시 파트는
   * 호출 전과 바이트 동일하다.
   *
   * `recordHistory: false`면 Undo 스택을 건드리지 않는다 — 트랜잭션·배치가 변경 전체를
   * 하나의 Undo 단위로 묶을 때 쓴다(A306).
   *
   * R1.1: `history`로 라벨·대상 ref·병합 키를 주면 히스토리 단위에 메타가 붙고, 같은
   * functionId·mergeKey·targetRef의 연속 변경이 열린 병합 체인 동안 하나의 단위로 병합된다.
   */
  execute<Req, Res>(
    operation: KernelOperation<Req, Res>,
    request: Req,
    options: KernelExecuteOptions = {},
  ): ExecutionResult<Res> {
    const started = monotonicMs();
    const before = this.currentRevision;

    // 종료 조건 #5 — breakChain은 이 명령 앞에서 체인을 강제로 끊는다.
    if (options.history?.breakChain) this.closeMergeChain();

    if (options.expectedRevision !== undefined && options.expectedRevision !== before.revision) {
      // 종료 조건 #2 — expectedRevision 불일치는 STALE_REVISION 실패와 동시에 체인을 폐기한다.
      this.closeMergeChain();
      return this.failure<Res>(operation, before, started, 'STALE_REVISION', {
        message: `문서 리비전이 ${before.revision}이다(기대 ${options.expectedRevision})`,
      });
    }

    if (operation.inputSchema) {
      const schema = validateSchema(request, operation.inputSchema);
      if (!schema.ok) {
        return this.failure<Res>(operation, before, started, 'INVALID_REQUEST', {
          message: describeViolations(schema),
          details: { violations: schema.violations },
        });
      }
    }
    if (operation.checkRequest) {
      const semantic = operation.checkRequest(request);
      if (!semantic.ok) {
        return this.failure<Res>(operation, before, started, 'INVALID_REQUEST', {
          message: describeViolations(semantic),
          details: { violations: semantic.violations },
        });
      }
    }

    // D-8 — 읽기 함수(mutates:false)는 스냅샷·digest·validate·save를 생략한다.
    if (operation.mutates === false) {
      try {
        const value = operation.run(request, this.context());
        return {
          ok: true,
          value,
          meta: this.meta(operation, before, [], started),
        };
      } catch (error) {
        return failResult<Res>(asOperationError(error), this.meta(operation, before, [], started));
      }
    }

    const snapshot = this.snapshot();
    const digestsBefore = digestParts(this.backend.parts);

    let value: Res;
    try {
      value = operation.run(request, this.context());
    } catch (error) {
      this.restore(snapshot);
      const operationErrorValue = asOperationError(error);
      return failResult<Res>(operationErrorValue, this.meta(operation, before, [], started));
    }

    try {
      const validation = this.backend.validate();
      if (!validation.ok) {
        this.restore(snapshot);
        return this.failure<Res>(operation, before, started, 'INTERNAL', {
          message: `기록 후 구조 검증 실패: ${validation.errors.join('; ')}`,
          details: { errors: validation.errors },
        });
      }
    } catch (error) {
      this.restore(snapshot);
      const operationErrorValue = asOperationError(error);
      return failResult<Res>(operationErrorValue, this.meta(operation, before, [], started));
    }

    const diff = diffPartDigests(digestsBefore, digestPartsReusing(digestsBefore, snapshot.parts, this.backend.parts));
    const changedParts = [...diff.added, ...diff.removed, ...diff.changed].sort();
    if (changedParts.length > 0) {
      this.currentBytes = this.backend.save();
      this.currentRevision = revisionOf(this.currentBytes, before);
      if (options.recordHistory !== false) this.recordCommandHistory(snapshot, operation.functionId, options.history);
    }

    return {
      ok: true,
      value,
      meta: this.meta(operation, before, changedParts, started),
    };
  }

  /**
   * 성공한 변경 명령 하나를 히스토리에 기록한다 — 열린 병합 체인·같은 functionId·mergeKey·
   * targetRef이면 새 단위를 만들지 않고 마지막 단위를 갱신한다.
   */
  private recordCommandHistory(snapshot: KernelSnapshot, functionId: string, history?: HistoryOptions): void {
    const mergeKey = history?.mergeKey;
    const canCoalesce = typeof mergeKey === 'string' && mergeKey.length > 0 && history?.coalesce !== false;
    const targetRef = history?.targetRef;

    if (
      canCoalesce &&
      this.openChain !== null &&
      this.openChain.functionId === functionId &&
      this.openChain.mergeKey === mergeKey &&
      this.openChain.targetRef === targetRef
    ) {
      const entry = this.undoStack[this.openChain.undoIndex];
      if (entry) {
        // 스냅샷(=체인 첫 명령 직전 상태)은 유지, 리비전·operationCount·라벨은 최신으로.
        const previous = entry.meta ?? { functionId, operationCount: 1 };
        entry.meta = {
          ...previous,
          ...(history?.label !== undefined ? { label: history.label } : {}),
          operationCount: (entry.meta?.operationCount ?? 1) + 1,
        };
        return;
      }
    }

    const meta: HistoryEntryMeta | undefined = history
      ? {
          ...(history.label !== undefined ? { label: history.label } : {}),
          functionId,
          ...(targetRef !== undefined ? { targetRef } : {}),
          operationCount: 1,
        }
      : undefined;
    this.undoStack.push({
      snapshot,
      ...(meta ? { meta } : {}),
      ...(canCoalesce ? { mergeKey: mergeKey as string } : {}),
    });
    this.trimHistory();
    this.redoStack.length = 0;
    this.openChain = canCoalesce
      ? { functionId, mergeKey: mergeKey as string, targetRef, undoIndex: this.undoStack.length - 1 }
      : null;
  }

  /** 실패 봉투 — 문서 바이트를 싣지 않는다. */
  private failure<Res>(
    operation: OperationMetaSource,
    before: DocumentRevision,
    started: number,
    code: ErrorCode,
    extra: { message: string; details?: Record<string, unknown>; partName?: string },
  ): ExecutionResult<Res> {
    const error = operationError(code, extra.message, {
      ...(extra.details ? { details: extra.details } : {}),
      ...(extra.partName ? { partName: extra.partName } : {}),
    });
    return failResult<Res>(error, this.meta(operation, before, [], started));
  }

  private meta(
    operation: OperationMetaSource,
    before: DocumentRevision,
    changedParts: string[],
    started: number,
  ): ExecutionMeta {
    const wrote = changedParts.length > 0;
    const bytesAfter = this.currentBytes;
    return metaFor({
      functionId: operation.functionId,
      functionVersion: operation.functionVersion,
      documentType: this.format,
      revisionBefore: before.revision,
      // 성공 쓰기는 execute()에서 `currentRevision = revisionOf(currentBytes)`로 이미 해시했다 —
      // 같은 바이트를 다시 SHA-256하지 않고 그 값을 쓴다(D-8).
      revisionAfter: wrote ? this.currentRevision.revision : before.revision,
      bytesBefore: before.byteLength,
      bytesAfter: bytesAfter.length,
      durationMs: Math.round((monotonicMs() - started) * 100) / 100,
      changedParts,
      unsupported: this.unsupported(),
    });
  }
}

function describeViolations(result: SchemaValidationResult): string {
  return result.violations.map((violation) => `${violation.path}: ${violation.message}`).join('; ');
}

/** `HistoryOptions`(또는 내부 메타)를 히스토리 단위 메타로 정규화한다. 없는 값은 키를 만들지 않는다. */
function historyEntryMetaOf(meta: HistoryOptions | HistoryEntryMeta): HistoryEntryMeta {
  const out: HistoryEntryMeta = {};
  if (meta.label !== undefined) out.label = meta.label;
  if ('functionId' in meta && meta.functionId !== undefined) out.functionId = meta.functionId;
  if (meta.targetRef !== undefined) out.targetRef = meta.targetRef;
  if ('operationCount' in meta && meta.operationCount !== undefined) out.operationCount = meta.operationCount;
  return out;
}

function stepMetaOf(meta: HistoryEntryMeta): Partial<HistoryStep> {
  return {
    ...(meta.label !== undefined ? { label: meta.label } : {}),
    ...(meta.functionId !== undefined ? { functionId: meta.functionId } : {}),
    ...(meta.targetRef !== undefined ? { targetRef: meta.targetRef } : {}),
    ...(meta.operationCount !== undefined ? { operationCount: meta.operationCount } : {}),
  };
}

function withUndoMeta(result: UndoRedoResult, meta: HistoryEntryMeta): UndoRedoResult {
  return {
    ...result,
    ...(meta.label !== undefined ? { label: meta.label } : {}),
    ...(meta.functionId !== undefined ? { functionId: meta.functionId } : {}),
    ...(meta.targetRef !== undefined ? { targetRef: meta.targetRef } : {}),
  };
}

/**
 * 메모리 파트 저장소 — 계약 `PartStore` 구현. 커널이 `ExecutionContext.parts`로 넘긴다.
 * 어댑터가 더 풍부한 저장소(OPC `PackagePartStore`)를 주면 그쪽이 우선한다.
 */
function memoryPartStore(parts: Map<string, Uint8Array>): PartStore {
  return {
    listParts: () => Promise.resolve([...parts.keys()]),
    hasPart: (name) => Promise.resolve(parts.has(name)),
    readPart: (name) => {
      const data = parts.get(name);
      return data ? Promise.resolve(data) : Promise.reject(new Error(`${name} 파트가 없다`));
    },
    writePart: (name, data) => {
      parts.set(name, data);
      return Promise.resolve();
    },
    deletePart: (name) => {
      parts.delete(name);
      return Promise.resolve();
    },
    relationshipsOf: () => Promise.resolve([]),
    contentTypesOf: () => Promise.resolve(null),
    partDigest: (name) => {
      const data = parts.get(name);
      return data ? Promise.resolve(sha256Hex(data)) : Promise.reject(new Error(`${name} 파트가 없다`));
    },
    toPackage: () => Promise.resolve(new Uint8Array()),
  };
}
