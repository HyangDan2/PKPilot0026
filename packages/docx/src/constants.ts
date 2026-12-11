/**
 * DOCX 공개 상수 — 문서 엔진·구조 편집·스키마가 같은 값을 쓴다.
 */

export const DOCX_DOCUMENT_PART = 'word/document.xml' as const;
export const DOCX_FUNCTION_VERSION = '1.2.0' as const;

export const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const HEADER_REL_TYPE = `${REL_NS}/header`;
export const FOOTER_REL_TYPE = `${REL_NS}/footer`;
export const HEADER_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';
export const FOOTER_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml';
export const RELS_CONTENT_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';
