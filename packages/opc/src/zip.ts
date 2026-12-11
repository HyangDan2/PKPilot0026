/**
 * ZIP 계층 — `Uint8Array` in, `Uint8Array` out. fflate 0.8.4 (MIT, 의존성 0).
 *
 * 원칙(WO-0000A에서 실측으로 확인된 것):
 *  - 파트 페이로드는 디코드/재인코딩하지 않는다. 컨테이너만 다시 만든다.
 *  - 출력은 결정론적이다(고정 mtime, 파트명 정렬, 고정 압축 레벨) → Node와 브라우저가
 *    같은 바이트를 낸다. 교차 런타임 동등성 검증의 전제.
 *  - 엔트리 이름은 열기 전에 검증한다(절대경로·`..`·NUL·드라이브 문자 거부).
 */

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { isSafePartName } from '@pkpilot0026/core';
import { PackageError } from './errors.js';

export interface ZipEntry {
  /** 패키지 내부 파트 이름 (예: `ppt/slides/slide1.xml`). */
  name: string;
  data: Uint8Array;
}

/** 재현 가능한 출력을 위한 고정 타임스탬프 (ZIP 에폭 1980-01-01). */
export const FIXED_ZIP_MTIME = new Date(Date.UTC(1980, 0, 1, 0, 0, 0));

/** 이미 압축된 미디어는 저장(stored)한다 — 재압축 이득이 없고 시간만 쓴다. */
const STORED_EXTENSIONS = new Set([
  'png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'emf', 'wmf', 'mp4', 'm4a', 'mp3', 'wav', 'zip',
  'xlsx', 'docx', 'pptx',
]);

function levelFor(name: string): 0 | 6 {
  const dot = name.lastIndexOf('.');
  const ext = dot >= 0 ? name.slice(dot + 1).toLowerCase() : '';
  return STORED_EXTENSIONS.has(ext) && name.includes('/media/') ? 0 : 6;
}

export function isDirectoryEntry(name: string): boolean {
  return name.endsWith('/');
}

/** 모든 파트를 읽는다. 순서는 ZIP 중앙 디렉터리를 따른다. */
export function unzipParts(bytes: Uint8Array): ZipEntry[] {
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes);
  } catch (error) {
    throw new PackageError(
      'INVALID_PACKAGE',
      `ZIP을 읽을 수 없다: ${error instanceof Error ? error.message : String(error)}`,
    );
  }
  const out: ZipEntry[] = [];
  for (const name of Object.keys(files)) {
    if (isDirectoryEntry(name)) continue;
    if (!isSafePartName(name)) {
      throw new PackageError('INVALID_PACKAGE', `안전하지 않은 ZIP 엔트리 이름: ${name}`, {
        partName: name,
      });
    }
    out.push({ name, data: files[name]! });
  }
  return out;
}

export function unzipMap(bytes: Uint8Array): Map<string, Uint8Array> {
  const map = new Map<string, Uint8Array>();
  for (const entry of unzipParts(bytes)) map.set(entry.name, entry.data);
  return map;
}

/** 결정론적 재패키징. `[Content_Types].xml`을 항상 첫 엔트리로 둔다(OPC 관례). */
export function zipParts(entries: readonly ZipEntry[]): Uint8Array {
  const ordered = [...entries].sort((a, b) => {
    if (a.name === '[Content_Types].xml') return -1;
    if (b.name === '[Content_Types].xml') return 1;
    return a.name < b.name ? -1 : a.name > b.name ? 1 : 0;
  });
  const payload: Record<string, [Uint8Array, { level: 0 | 6; mtime: Date }]> = {};
  for (const entry of ordered) {
    if (isDirectoryEntry(entry.name)) continue;
    if (!isSafePartName(entry.name)) {
      throw new PackageError('INVALID_PACKAGE', `안전하지 않은 파트 이름: ${entry.name}`, {
        partName: entry.name,
      });
    }
    payload[entry.name] = [entry.data, { level: levelFor(entry.name), mtime: FIXED_ZIP_MTIME }];
  }
  return zipSync(payload, { level: 6, mtime: FIXED_ZIP_MTIME });
}

/** 파트 텍스트. OOXML 파트는 UTF-8이며 BOM이 붙을 수 있다. */
export function partText(data: Uint8Array): string {
  const text = strFromU8(data);
  return text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
}

export function textBytes(text: string): Uint8Array {
  return strToU8(text);
}

/** XML 파트인가(관계 파트·VML 포함). */
export function isXmlPart(name: string): boolean {
  const lower = name.toLowerCase();
  return lower.endsWith('.xml') || lower.endsWith('.rels') || lower.endsWith('.vml');
}
