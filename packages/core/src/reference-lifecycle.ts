/**
 * Stable Object Reference 수명주기 — WO-0003A A307.
 *
 * 참조는 “문서 안의 주소”다. 편집이 일어나면 주소가 바뀔 수 있다:
 *  - PPTX 도형: `partName + shapeId`는 안정적이지만 `slideIndex`(표시용)는 바뀐다.
 *  - DOCX 문단/런: 인덱스 기반이라 문단 삽입·삭제로 밀린다.
 *  - 표 셀·차트 시리즈: 행/시리즈 삽입으로 밀린다.
 *
 * 정책(명시적):
 *  1. 먼저 원래 주소로 해석한다. 그 자리에 **같은 객체(지문 일치)**가 있으면 `valid`.
 *  2. 주소가 비었거나 다른 객체가 들어왔으면, 발급 시 기록한 지문으로 **문서 전체에서
 *     유일한 객체**를 찾는다. 하나면 `moved`(+`canonicalRef`), 여럿이면 `invalidated(ambiguous)`.
 *  3. 찾지 못하면 `invalidated(not-found)`. 무효 참조를 `found:true`로 바꾸지 않는다.
 *
 * 지문은 발급 시점의 값(텍스트·shapeId·kind·partName)이다. 세션 메모리에만 남기며
 * 문서에 쓰지 않는다.
 */

import type {
  ObjectReferenceCheck,
  ObjectSummary,
  ReferenceStatus,
  ResolvedObjectReference,
} from '@pkpilot0026/contracts';

export interface ReferenceFingerprint {
  ref: string;
  kind: string;
  partName: string;
  objectId: string | null;
  text: string | null;
  /** 위치 힌트(인덱스). 지문 일치 판정에는 쓰지 않는다. */
  index: number | null;
}

/** 참조가 지문을 갖는 종류 — 텍스트를 가진 객체는 텍스트가 신원의 핵심이다. 표는 objectId가 없어 구조 요약(행·열 수 + 첫 셀 텍스트)을 `text`로 비교한다(m-1). */
const TEXT_KINDS = new Set(['run', 'paragraph', 'tableCell', 'table', 'shape', 'notes', 'headerFooter', 'chartSeries']);

export function fingerprintOf(summary: ObjectSummary): ReferenceFingerprint {
  return {
    ref: summary.ref ?? '',
    kind: summary.object.kind,
    partName: summary.object.partName,
    objectId: summary.object.objectId ?? null,
    text: summary.text ?? null,
    index: numericIndex(summary),
  };
}

function numericIndex(summary: ObjectSummary): number | null {
  const locator = summary.object.locator;
  for (const key of ['paragraphIndex', 'runIndex', 'slideIndex', 'seriesIndex', 'row']) {
    const value = locator[key];
    if (typeof value === 'number') return value;
  }
  return null;
}

/**
 * 세션 단위 참조 장부. `inspect()`가 발급한 참조의 지문을 기억한다.
 * 문서에 저장하지 않으므로 열 때마다 새로 채운다(참조 자체는 문자열이라 영속 가능).
 */
export class ReferenceLedger {
  private readonly entries = new Map<string, ReferenceFingerprint>();

  /**
   * 발급 시점의 지문을 기억한다. 이미 있으면 **덮어쓰지 않는다** — 같은 주소에 다른 객체가
   * 들어온 것을 이동으로 판정하려면 발급 당시 지문이 남아 있어야 한다.
   */
  remember(summary: ObjectSummary): ReferenceFingerprint | null {
    const fingerprint = fingerprintOf(summary);
    if (!fingerprint.ref) return null;
    const existing = this.entries.get(fingerprint.ref);
    if (existing) return existing;
    this.entries.set(fingerprint.ref, fingerprint);
    return fingerprint;
  }

  rememberAll(summaries: readonly ObjectSummary[]): void {
    for (const summary of summaries) this.remember(summary);
  }

  get(ref: string): ReferenceFingerprint | undefined {
    return this.entries.get(ref);
  }

  /** 참조를 새 주소로 옮긴다(호출자가 moved를 수락했을 때). */
  rebind(previousRef: string, next: ReferenceFingerprint): void {
    this.entries.delete(previousRef);
    if (next.ref) this.entries.set(next.ref, next);
  }

  invalidate(ref: string): void {
    this.entries.delete(ref);
  }

  /** 지금 장부의 스냅숏 — `inspect()`가 장부를 새로 채우기 전의 상태를 비교할 때 쓴다. */
  snapshot(): Map<string, ReferenceFingerprint> {
    return new Map(this.entries);
  }

  size(): number {
    return this.entries.size;
  }
}

export interface ReferenceCheckOptions {
  ref: string;
  revision: string;
  resolve: (ref: string) => ResolvedObjectReference;
  /** 현재 문서가 가진 모든 객체 요약(inspect와 같은 원천). */
  objects: () => ObjectSummary[];
  /** 현재 해석 결과에서 유효한 참조를 다시 만든다. */
  canonicalRef: (resolved: ResolvedObjectReference) => string | null;
  ledger: ReferenceLedger;
}

function sameFingerprint(a: ReferenceFingerprint, b: ReferenceFingerprint): boolean {
  if (a.kind !== b.kind) return false;
  if (a.partName !== b.partName) return false;
  if (a.objectId !== null && b.objectId !== null && a.objectId !== b.objectId) return false;
  if (TEXT_KINDS.has(a.kind)) {
    if ((a.text ?? '') !== (b.text ?? '')) return false;
  }
  if (a.kind === 'chartSeries' && a.index !== b.index) return false;
  return true;
}

function baseCheck(
  ref: string,
  resolved: ResolvedObjectReference,
  revision: string,
  status: ReferenceStatus,
  extra: { reason?: string; canonicalRef?: string | null; found?: boolean },
): ObjectReferenceCheck {
  const canonicalRef = extra.canonicalRef ?? null;
  return {
    ...resolved,
    found: extra.found ?? resolved.found,
    status,
    ...(extra.reason ? { reason: extra.reason } : {}),
    ...(canonicalRef ? { canonicalRef } : {}),
    outdated: status === 'invalidated' || (canonicalRef !== null && canonicalRef !== ref),
    previousRef: ref,
    revision,
  };
}

/**
 * 참조 하나의 수명주기를 판정한다. 순수 계산이며 문서를 바꾸지 않는다.
 */
export function checkReference(options: ReferenceCheckOptions): ObjectReferenceCheck {
  const { ref, ledger } = options;
  // objects()가 inspect를 거쳐 새 ref를 장부에 더할 수 있으므로, 판정 전 장부를 먼저 뜬다.
  const ledgerAtStart = ledger.snapshot();
  const resolved = options.resolve(ref);
  const expected = ledger.get(ref);

  if (resolved.found) {
    const current = options.objects().find((summary) => summary.ref === ref);
    // 기존 지문을 현재 객체로 덮어쓰지 않는다 — 그러면 이동을 'valid'로 오판한다.
    if (current && !expected) ledger.remember(current);
    const currentFingerprint = current ? fingerprintOf(current) : null;
    const sameObject =
      expected === null ||
      expected === undefined ||
      currentFingerprint === null ||
      sameFingerprint(expected, currentFingerprint);

    if (sameObject) {
      const canonicalRef = options.canonicalRef(resolved);
      const resolvedIndex = resolved.slideIndex ?? null;
      const indexChanged =
        expected !== undefined &&
        expected.index !== null &&
        (currentFingerprint?.index ?? resolvedIndex) !== expected.index;
      return baseCheck(ref, resolved, options.revision, indexChanged ? 'moved' : 'valid', {
        ...(indexChanged ? { reason: 'index-shifted' } : {}),
        canonicalRef,
      });
    }
  }

  // 원래 주소에 없다/다른 객체다 — 지문으로 이동한 객체를 찾는다.
  if (!expected) {
    return baseCheck(ref, resolved, options.revision, 'invalidated', {
      found: false,
      reason: 'unknown-reference',
    });
  }

  const matches = options
    .objects()
    .map((summary) => fingerprintOf(summary))
    .filter((candidate) => candidate.ref !== '' && sameFingerprint(expected, candidate));

  if (matches.length === 1) {
    const match = matches[0]!;
    // 표는 지문이 구조 요약(행×열:첫 셀 텍스트)이라 같은 지문을 가진 별개 표가 실제로 둘일 수 있다(m-1).
    // 그런 표가 자기 주소에서 발급 지문 그대로 살아 있으면(안정된 쌍둥이), 원래 주소의 표는 '이동'한 것이
    // 아니라 제자리에서 바뀐 것이므로 다른 표를 moved(canonicalRef)로 가리키지 않고 보수적으로 무효화한다.
    const pinned = ledgerAtStart.get(match.ref);
    if (match.kind === 'table' && pinned && sameFingerprint(pinned, match)) {
      return baseCheck(ref, resolved, options.revision, 'invalidated', {
        found: false,
        reason: `ambiguous (fingerprint collision with ${match.ref})`,
      });
    }
    const resolvedMatch = options.resolve(match.ref);
    const canonicalRef = options.canonicalRef(resolvedMatch) ?? match.ref;
    return baseCheck(ref, { ...resolvedMatch, ref }, options.revision, 'moved', {
      found: true,
      reason: 'index-shifted',
      canonicalRef,
    });
  }
  if (matches.length > 1) {
    return baseCheck(ref, resolved, options.revision, 'invalidated', {
      found: false,
      reason: `ambiguous (${matches.length} candidates)`,
    });
  }
  return baseCheck(ref, resolved, options.revision, 'invalidated', {
    found: false,
    reason: 'not-found',
  });
}
