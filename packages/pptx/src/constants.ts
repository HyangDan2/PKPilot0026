/**
 * PPTX 공개 상수 — 문서 엔진과 구조 편집이 같은 값을 쓴다(순환 import 방지).
 */

export const PPTX_PRESENTATION_PART = 'ppt/presentation.xml' as const;
export const PPTX_FUNCTION_VERSION = '1.0.0' as const;
export const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const SLIDE_REL_TYPE = `${REL_NS}/slide`;
export const NOTES_SLIDE_REL_TYPE = `${REL_NS}/notesSlide`;
export const NOTES_MASTER_REL_TYPE = `${REL_NS}/notesMaster`;
export const SLIDE_LAYOUT_REL_TYPE = `${REL_NS}/slideLayout`;
export const SLIDE_MASTER_REL_TYPE = `${REL_NS}/slideMaster`;
export const SLIDE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';
export const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
export const NOTES_SLIDE_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml';
export const RELS_CONTENT_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';
