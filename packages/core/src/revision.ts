/**
 * 리비전 — 콘텐츠 주소. 엔진·런타임이 달라도 같은 바이트면 같은 리비전이다.
 */

import type { DocumentIdentity, DocumentRevision } from '@pkpilot0026/contracts';

import { contentHash, revisionId } from './sha256.js';

/** 문서를 새로 열 때의 정체성을 발급한다. */
export function identityFor(
  documentType: DocumentIdentity['documentType'],
  bytes: Uint8Array,
  options: { documentId?: string; source?: DocumentIdentity['source'] } = {},
): DocumentIdentity {
  return {
    documentId: options.documentId ?? deriveDocumentId(documentType, bytes),
    documentType,
    contentHash: contentHash(bytes),
    byteLength: bytes.length,
    ...(options.source ? { source: options.source } : {}),
  };
}

/**
 * 호출자가 id를 주지 않았을 때의 기본값.
 * 콘텐츠 주소라서 같은 파일을 다시 열면 같은 id가 나오고, 저장 후 재열기에서도 유지된다.
 */
export function deriveDocumentId(documentType: string, bytes: Uint8Array): string {
  return `doc:${documentType}:${revisionId(bytes).slice('sha256:'.length)}`;
}

/** 바이트의 리비전. `parent`를 주면 계보가 남는다. */
export function revisionOf(
  bytes: Uint8Array,
  parent?: DocumentRevision | string,
  at: string = new Date(0).toISOString(),
): DocumentRevision {
  const parentRevision = typeof parent === 'string' ? parent : parent?.revision;
  return {
    revision: revisionId(bytes),
    algorithm: 'sha256',
    byteLength: bytes.length,
    ...(parentRevision ? { parentRevision } : {}),
    at,
  };
}

export interface ParsedRevision {
  hex: string;
  byteLength: number;
}

/** `sha256:<12hex>:<len>`을 해부한다. 형식이 다르면 `null`. */
export function parseRevision(value: string): ParsedRevision | null {
  const match = /^sha256:([0-9a-f]{12}):(\d+)$/.exec(value);
  if (!match) return null;
  return { hex: match[1]!, byteLength: Number(match[2]) };
}

/** 리비전이 그 바이트와 일치하는가(낙관적 잠금 검사). */
export function revisionMatches(bytes: Uint8Array, expected: string): boolean {
  return revisionId(bytes) === expected;
}

/** 문서 정체성의 `contentHash`가 실제 바이트와 맞는가. */
export function verifyDocumentIdentity(identity: DocumentIdentity, bytes: Uint8Array): boolean {
  return identity.contentHash === contentHash(bytes) && identity.byteLength === bytes.length;
}
