/**
 * `[Content_Types].xml` 해석/재작성.
 *
 * Override가 Default보다 우선한다. 속성 순서는 스펙이 보장하지 않으므로 두 순서를 모두
 * 받아들인다. 파트를 추가·삭제할 때만 재작성하고, 그 외에는 원본 바이트를 건드리지 않는다.
 */

import { PackageError } from './errors.js';
import { partText } from './zip.js';

export interface ContentTypes {
  /** 확장자(소문자) → 미디어 타입. */
  defaults: Map<string, string>;
  /** `/part/name` → 미디어 타입. */
  overrides: Map<string, string>;
}

export const CONTENT_TYPES_PART = '[Content_Types].xml';

export function parseContentTypes(data: Uint8Array | undefined): ContentTypes {
  const defaults = new Map<string, string>();
  const overrides = new Map<string, string>();
  if (!data) return { defaults, overrides };
  const xml = partText(data);
  for (const match of xml.matchAll(/<Default\s+[^>]*Extension="([^"]+)"[^>]*ContentType="([^"]+)"[^>]*\/?>/g)) {
    defaults.set(match[1]!.toLowerCase(), match[2]!);
  }
  for (const match of xml.matchAll(/<Default\s+[^>]*ContentType="([^"]+)"[^>]*Extension="([^"]+)"[^>]*\/?>/g)) {
    if (!defaults.has(match[2]!.toLowerCase())) defaults.set(match[2]!.toLowerCase(), match[1]!);
  }
  for (const match of xml.matchAll(/<Override\s+[^>]*PartName="([^"]+)"[^>]*ContentType="([^"]+)"[^>]*\/?>/g)) {
    overrides.set(match[1]!, match[2]!);
  }
  for (const match of xml.matchAll(/<Override\s+[^>]*ContentType="([^"]+)"[^>]*PartName="([^"]+)"[^>]*\/?>/g)) {
    if (!overrides.has(match[2]!)) overrides.set(match[2]!, match[1]!);
  }
  return { defaults, overrides };
}

/** 파트 하나의 콘텐츠 타입. Override → Default 순. */
export function contentTypeOf(contentTypes: ContentTypes, partName: string): string | null {
  const override = contentTypes.overrides.get(`/${partName}`);
  if (override) return override;
  const dot = partName.lastIndexOf('.');
  if (dot < 0) return null;
  return contentTypes.defaults.get(partName.slice(dot + 1).toLowerCase()) ?? null;
}

/** 콘텐츠 타입 표에 등록되지 않은 파트 목록(구조 검증용). */
export function partsWithoutContentType(contentTypes: ContentTypes, partNames: Iterable<string>): string[] {
  const missing: string[] = [];
  for (const name of partNames) {
    if (name === CONTENT_TYPES_PART) continue;
    if (!contentTypeOf(contentTypes, name)) missing.push(name);
  }
  return missing;
}

/** 루트 요소의 시작/끝 태그를 원문 그대로 보존하며 자식만 다시 만든다. */
export function buildContentTypesXml(contentTypes: ContentTypes): string {
  const defaults = [...contentTypes.defaults.entries()]
    .map(([extension, type]) => `<Default Extension="${escapeAttr(extension)}" ContentType="${escapeAttr(type)}"/>`)
    .join('');
  const overrides = [...contentTypes.overrides.entries()]
    .map(([partName, type]) => `<Override PartName="${escapeAttr(partName)}" ContentType="${escapeAttr(type)}"/>`)
    .join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults}${overrides}</Types>`;
}

/** 재작성 전 원본의 루트 태그를 유지하고 싶을 때 쓴다. */
export function rebuildContentTypesXml(originalXml: string, contentTypes: ContentTypes): string {
  const bodyStart = originalXml.search(/<Types\b/);
  if (bodyStart < 0) {
    throw new PackageError('INVALID_PACKAGE', `${CONTENT_TYPES_PART}에 Types 루트가 없다`);
  }
  const openEnd = originalXml.indexOf('>', bodyStart);
  const closeStart = originalXml.lastIndexOf('</Types>');
  if (openEnd < 0 || closeStart < 0) {
    throw new PackageError('INVALID_PACKAGE', `${CONTENT_TYPES_PART} 구조가 잘렸다`);
  }
  const prefix = originalXml.slice(0, openEnd + 1);
  const suffix = originalXml.slice(closeStart);
  const defaults = [...contentTypes.defaults.entries()]
    .map(([extension, type]) => `<Default Extension="${escapeAttr(extension)}" ContentType="${escapeAttr(type)}"/>`)
    .join('');
  const overrides = [...contentTypes.overrides.entries()]
    .map(([partName, type]) => `<Override PartName="${escapeAttr(partName)}" ContentType="${escapeAttr(type)}"/>`)
    .join('');
  return `${prefix}${defaults}${overrides}${suffix}`;
}

function escapeAttr(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
}
