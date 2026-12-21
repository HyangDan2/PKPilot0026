/**
 * 저장 상태(배지) 판정 — R1.1 Q11 (D3).
 *
 * "저장 안 됨 / 저장됨"은 편집 명령이 몇 번 돌았는지가 아니라 **지금 문서가 마지막
 * 저장본과 같은 내용인가**로 정한다. 엔진 리비전은 내용 주소(바이트 해시)라서
 *   · 트랜잭션 commit(내용 그대로) → 리비전 그대로
 *   · 트랜잭션 abort(시작 스냅샷 복원) → 시작 시점 리비전으로 복귀
 *   · undo/redo → 스냅샷의 리비전으로 복귀
 *   · 같은 텍스트로 set(변경 파트 0) → 리비전 그대로
 * 가 자연스럽게 성립한다. 그래서 수동 dirty 플래그를 명령마다 켜고 끄는 대신
 * `현재 리비전 !== 마지막 저장 리비전`으로 계산하면 begin → 편집 → commit → abort →
 * undo → 모드 전환 대화상자 표시 시점이 모두 정확해진다.
 */

export interface OfficeDirtyInput {
  /** 열린 PPTX·DOCX 문서의 현재 리비전. 문서가 없으면 null. */
  readonly currentRevision: string | null;
  /** 마지막으로 저장(또는 열기 직후) 시점의 리비전. */
  readonly savedRevision: string | null;
  /** 현재 문서의 파트 내용 지문(office.contentDigest). */
  readonly currentDigest?: string | null;
  /** 마지막 저장본의 파트 내용 지문. */
  readonly savedDigest?: string | null;
  /** 입력칸에만 있고 아직 엔진에 반영되지 않은 텍스트가 있는가. */
  readonly draftPending?: boolean;
}

/**
 * 저장 배지가 "저장 안 됨"을 가리켜야 하는가.
 *
 * 1) 리비전이 같으면 같은 내용이다.
 * 2) 리비전이 달라도 파트 내용 지문이 같으면 같은 내용이다 — abort·undo 직후처럼
 *    파트는 저장본 그대로인데 엔진이 ZIP 컨테이너를 재직렬화해 리비전(바이트 해시)만
 *    달라진 경우를 잡는다.
 */
export function isOfficeDirty({
  currentRevision,
  savedRevision,
  currentDigest = null,
  savedDigest = null,
  draftPending = false,
}: OfficeDirtyInput): boolean {
  if (draftPending) return true;
  if (currentRevision === null) return false;
  if (currentRevision === savedRevision) return false;
  if (currentDigest !== null && savedDigest !== null && currentDigest === savedDigest) return false;
  return true;
}

/** 저장본과 현재를 함께 기록하는 표식 — 열기·저장 성공 시점에 찍는다. */
export interface OfficeSaveMark {
  readonly revision: string;
  readonly digest: string;
}

export function markSaved(doc: { revision(): string; contentDigest(): string }): OfficeSaveMark {
  return { revision: doc.revision(), digest: doc.contentDigest() };
}

/** PPTX/DOCX 배지 문구 — Header·StatusBar와 같은 우선순위(저장 중 > 실패 > 안 됨 > 저장됨). */
export function officeSaveBadgeText(input: {
  readonly saving: boolean;
  readonly saveError: boolean;
  readonly dirty: boolean;
}): string {
  if (input.saving) return '저장 중…';
  if (input.saveError) return '저장 실패';
  return input.dirty ? '저장 안 됨' : '저장됨';
}
