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

import { DEFAULT_EXECUTION_LIMITS, type ExecutionLimits } from '@pkpilot0026/contracts';
import { checkPackageLimits, isSafePartName } from '@pkpilot0026/core';
import { PackageError } from './errors.js';

export interface ZipEntry {
  /** 패키지 내부 파트 이름 (예: `ppt/slides/slide1.xml`). */
  name: string;
  data: Uint8Array;
}

/** 중앙 디렉터리에서 읽은 엔트리 메타데이터 — 압축을 풀기 **전**에 한도를 본다. */
export interface ZipDirectoryEntry {
  name: string;
  compressedSize: number;
  uncompressedSize: number;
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

/* -------------------------------------------------------------------------- */
/* 중앙 디렉터리 사전 검사 (A407)                                             */
/* -------------------------------------------------------------------------- */

const EOCD_SIGNATURE = 0x06054b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const ZIP64_MARKER = 0xffffffff;

function readU16(bytes: Uint8Array, offset: number): number {
  return bytes[offset]! | (bytes[offset + 1]! << 8);
}

function readU32(bytes: Uint8Array, offset: number): number {
  return (
    (bytes[offset]! |
      (bytes[offset + 1]! << 8) |
      (bytes[offset + 2]! << 16) |
      (bytes[offset + 3]! << 24)) >>>
    0
  );
}

/**
 * ZIP 중앙 디렉터리를 해석한다. **전개하지 않고** 엔트리 이름·압축/전개 크기만 읽는다.
 *
 * 왜 필요한가: `unzipSync`는 호출 즉시 전부 전개한다. ZIP Bomb은 중앙 디렉터리에
 * 전개 크기를 미리 적어 두므로, 여기서 거르면 4GB 짜리 파트를 메모리에 올리기 전에
 * `LIMIT_EXCEEDED`로 끝낼 수 있다. ZIP64(4GB 초과)는 크기를 알 수 없어 표식으로 남기고
 * 전개 후 검사에 맡긴다(문서 한도 64MB·512MB보다 큰 파일은 현실적으로 열지 않는다).
 */
export function readZipDirectory(bytes: Uint8Array): ZipDirectoryEntry[] {
  if (bytes.length < 22) {
    throw new PackageError('INVALID_PACKAGE', 'ZIP을 읽을 수 없다: 데이터가 너무 짧다');
  }
  let eocd = -1;
  const floor = Math.max(0, bytes.length - 65_557);
  for (let i = bytes.length - 22; i >= floor; i--) {
    if (readU32(bytes, i) === EOCD_SIGNATURE) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) {
    throw new PackageError('INVALID_PACKAGE', 'ZIP을 읽을 수 없다: 중앙 디렉터리(EOCD)가 없다');
  }

  const count = readU16(bytes, eocd + 10);
  const directorySize = readU32(bytes, eocd + 12);
  const directoryOffset = readU32(bytes, eocd + 16);
  if (directoryOffset === ZIP64_MARKER || directorySize === ZIP64_MARKER) {
    throw new PackageError('INVALID_PACKAGE', 'ZIP64 패키지는 지원하지 않는다', {
      details: { reason: 'zip64' },
    });
  }
  if (directoryOffset + directorySize > bytes.length) {
    throw new PackageError('INVALID_PACKAGE', 'ZIP을 읽을 수 없다: 중앙 디렉터리가 파일 범위를 벗어난다');
  }

  const entries: ZipDirectoryEntry[] = [];
  let cursor = directoryOffset;
  for (let index = 0; index < count; index++) {
    if (cursor + 46 > bytes.length || readU32(bytes, cursor) !== CENTRAL_SIGNATURE) {
      throw new PackageError('INVALID_PACKAGE', 'ZIP을 읽을 수 없다: 중앙 디렉터리 엔트리가 손상됐다', {
        details: { entryIndex: index },
      });
    }
    const compressedSize = readU32(bytes, cursor + 20);
    const uncompressedSize = readU32(bytes, cursor + 24);
    const nameLength = readU16(bytes, cursor + 28);
    const extraLength = readU16(bytes, cursor + 30);
    const commentLength = readU16(bytes, cursor + 32);
    const nameStart = cursor + 46;
    const nameEnd = nameStart + nameLength;
    if (nameEnd > bytes.length) {
      throw new PackageError('INVALID_PACKAGE', 'ZIP을 읽을 수 없다: 엔트리 이름이 파일 범위를 벗어난다', {
        details: { entryIndex: index },
      });
    }
    const name = strFromU8(bytes.subarray(nameStart, nameEnd));
    entries.push({
      name,
      compressedSize: compressedSize === ZIP64_MARKER ? Number.POSITIVE_INFINITY : compressedSize,
      uncompressedSize: uncompressedSize === ZIP64_MARKER ? Number.POSITIVE_INFINITY : uncompressedSize,
    });
    cursor = nameEnd + extraLength + commentLength;
  }
  return entries;
}

/**
 * 전개 전 한도·이름 검사. ZIP Bomb·엔트리 폭주·중복 이름·경로 탈출을 여기서 막는다.
 * 통과하면 `unzipSync`가 안전하게 전개할 수 있다.
 */
export function inspectZipEntries(
  bytes: Uint8Array,
  limits: ExecutionLimits = DEFAULT_EXECUTION_LIMITS,
): ZipDirectoryEntry[] {
  const directory = readZipDirectory(bytes);
  const files = directory.filter((entry) => !isDirectoryEntry(entry.name));

  const seen = new Set<string>();
  for (const entry of files) {
    if (!isSafePartName(entry.name)) {
      throw new PackageError('INVALID_PACKAGE', `안전하지 않은 ZIP 엔트리 이름: ${entry.name}`, {
        partName: entry.name,
      });
    }
    if (seen.has(entry.name)) {
      throw new PackageError('INVALID_PACKAGE', `ZIP 엔트리 이름이 중복됐다: ${entry.name}`, {
        partName: entry.name,
      });
    }
    seen.add(entry.name);
  }

  let totalBytes = 0;
  let largest: { partName: string; bytes: number } | undefined;
  for (const entry of files) {
    totalBytes += entry.uncompressedSize;
    if (!largest || entry.uncompressedSize > largest.bytes) {
      largest = { partName: entry.name, bytes: entry.uncompressedSize };
    }
  }
  const violations = checkPackageLimits(
    { partCount: files.length, totalBytes, ...(largest ? { largestPart: largest } : {}) },
    limits,
  );
  if (violations.length) {
    throw new PackageError('LIMIT_EXCEEDED', violations.map((v) => v.message).join('; '), {
      details: { violations },
    });
  }
  return files;
}

/** 모든 파트를 읽는다. 순서는 ZIP 중앙 디렉터리를 따른다. */
export function unzipParts(
  bytes: Uint8Array,
  limits: ExecutionLimits = DEFAULT_EXECUTION_LIMITS,
): ZipEntry[] {
  inspectZipEntries(bytes, limits);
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

export function unzipMap(
  bytes: Uint8Array,
  limits: ExecutionLimits = DEFAULT_EXECUTION_LIMITS,
): Map<string, Uint8Array> {
  const map = new Map<string, Uint8Array>();
  for (const entry of unzipParts(bytes, limits)) map.set(entry.name, entry.data);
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
