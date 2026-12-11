/**
 * 문서 id 발급·영속 — 계약 v0.2.0은 `documentId`를 **호출자가 발급·영속**하도록 한다.
 *
 * 같은 파일(같은 내용 해시)을 다시 열면 같은 id를 쓰도록 브라우저 저장소에 매핑을 남긴다.
 * 저장 후 내용이 바뀌면 새 리비전이 되지만 문서 id는 그대로다(정체성 유지).
 */
import { revisionId } from '@pkpilot0026/core';

const KEY_PREFIX = 'hd2lab.office.documentId:';

function storage(): Storage | null {
  try {
    return window.localStorage;
  } catch {
    return null;
  }
}

/** 파일명 + 내용 해시로 문서 id를 조회하고, 없으면 새로 발급해 영속한다. */
export function documentIdFor(fileName: string, bytes: Uint8Array): string {
  const contentKey = `${KEY_PREFIX}${fileName}:${revisionId(bytes)}`;
  const store = storage();
  const existing = store?.getItem(contentKey);
  if (existing !== null && existing !== undefined && existing !== '') return existing;

  const id =
    typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
      ? `doc:${crypto.randomUUID()}`
      : `doc:${revisionId(bytes)}`;
  try {
    store?.setItem(contentKey, id);
  } catch {
    /* 저장소가 막힌 환경(프라이빗 모드) — 세션 안에서만 유지한다 */
  }
  return id;
}

/** 새 문서용 id. */
export function newDocumentId(): string {
  return typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
    ? `doc:${crypto.randomUUID()}`
    : `doc:local-${Date.now().toString(36)}`;
}
