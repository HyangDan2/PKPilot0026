/**
 * ZIP(OPC 컨테이너) 읽기/쓰기 — `fflate`(MIT) 위의 얇은 래퍼.
 *
 * 브라우저와 Node가 같은 `Uint8Array` 경계를 쓴다. `node:zlib`·Buffer·fs 비의존.
 *
 * WO-0004B(B410) 방어:
 *  - 전개(unzip) **전에** 중앙 디렉터리를 직접 읽어 ZIP64·중복 이름·경로 탈출·크기 폭탄을 거른다.
 *  - 암호화된 ZIP 엔트리(플래그 bit 0)는 `UNSUPPORTED_FEATURE`로 거부한다.
 *  - 한도는 `ZipLimits`로 호출자가 낮출 수 있다(테스트·호출자 정책).
 */
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export interface ZipEntry {
  readonly name: string;
  readonly data: Uint8Array;
}

export interface ZipReadResult {
  readonly entries: readonly ZipEntry[];
  readonly names: readonly string[];
}

/** ZIP 방어 오류 코드 — 계약 오류 코드 이름을 그대로 쓴다. */
export type ZipErrorCode = 'INVALID_PACKAGE' | 'LIMIT_EXCEEDED' | 'UNSUPPORTED_FEATURE';

export class ZipFormatError extends Error {
  readonly code: ZipErrorCode;
  /** 기계 판독용 세부 사유(문서·테스트가 참조). */
  readonly reason: string;

  constructor(message: string, code: ZipErrorCode = 'INVALID_PACKAGE', reason = 'zip-format') {
    super(message);
    this.name = 'ZipFormatError';
    this.code = code;
    this.reason = reason;
  }
}

/** ZIP 전개 한도 — 기본값은 R1.0 문서(수십 MB)를 넉넉히 넘고 폭탄은 막는 수준. */
export interface ZipLimits {
  /** 엔트리 수 상한. */
  readonly maxEntries: number;
  /** 엔트리 하나의 전개 크기 상한(바이트). */
  readonly maxEntryBytes: number;
  /** 전체 전개 크기 상한(바이트). */
  readonly maxTotalBytes: number;
  /** 1MiB를 넘는 엔트리에 적용하는 압축률 상한(전개/압축). */
  readonly maxCompressionRatio: number;
}

export const DEFAULT_ZIP_LIMITS: ZipLimits = {
  maxEntries: 16_384,
  maxEntryBytes: 128 * 1024 * 1024,
  maxTotalBytes: 512 * 1024 * 1024,
  maxCompressionRatio: 200,
};

/** 테스트·정책용 엄격 한도(작은 파일만 허용). */
export const STRICT_ZIP_LIMITS: ZipLimits = {
  maxEntries: 512,
  maxEntryBytes: 4 * 1024 * 1024,
  maxTotalBytes: 8 * 1024 * 1024,
  maxCompressionRatio: 50,
};

const LOCAL_FILE_SIGNATURE = 0x04034b50;
const CENTRAL_DIRECTORY_SIGNATURE = 0x02014b50;
const END_OF_CENTRAL_DIRECTORY = 0x06054b50;
const ZIP64_END_OF_CENTRAL_DIRECTORY_LOCATOR = 0x07064b50;
const CFB_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;

function readUint16(bytes: Uint8Array, offset: number): number {
  return ((bytes[offset] ?? 0) | ((bytes[offset + 1] ?? 0) << 8)) >>> 0;
}

function readUint32(bytes: Uint8Array, offset: number): number {
  return (
    ((bytes[offset] ?? 0) |
      ((bytes[offset + 1] ?? 0) << 8) |
      ((bytes[offset + 2] ?? 0) << 16) |
      ((bytes[offset + 3] ?? 0) << 24)) >>>
    0
  );
}


/** ZIP 시그니처(`PK\x03\x04`) 여부 — 확장자 없이도 컨테이너를 식별한다. */
export function hasZipSignature(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 4) return false;
  return readUint32(bytes, 0) === LOCAL_FILE_SIGNATURE || readUint32(bytes, 0) === END_OF_CENTRAL_DIRECTORY;
}

/** 암호화 OOXML(CFB/OLE 컨테이너) 시그니처 여부 — ZIP이 아니다. */
export function hasCfbSignature(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 8) return false;
  return CFB_SIGNATURE.every((value, index) => bytes[index] === value);
}

export interface ZipEntryInfo {
  readonly name: string;
  readonly compressedBytes: number;
  readonly uncompressedBytes: number;
  readonly versionNeeded: number;
  readonly flags: number;
}

export interface ZipDirectory {
  readonly entries: readonly ZipEntryInfo[];
  readonly zip64: boolean;
  readonly commentBytes: number;
}

function findEndOfCentralDirectory(bytes: Uint8Array): number {
  const minimum = Math.max(0, bytes.byteLength - 0xffff - 22);
  for (let offset = bytes.byteLength - 22; offset >= minimum; offset -= 1) {
    if (readUint32(bytes, offset) === END_OF_CENTRAL_DIRECTORY) return offset;
  }
  return -1;
}

function assertSafeEntryName(name: string): void {
  if (name.startsWith('/') || name.startsWith('\\') || /^[A-Za-z]:/.test(name)) {
    throw new ZipFormatError(`절대 경로 엔트리는 허용하지 않습니다: ${name}`, 'INVALID_PACKAGE', 'path-traversal');
  }
  const segments = name.split(/[\\/]/);
  if (segments.some((segment) => segment === '..')) {
    throw new ZipFormatError(`경로 탈출 엔트리(ZIP Slip)입니다: ${name}`, 'INVALID_PACKAGE', 'path-traversal');
  }
}

/**
 * ZIP 중앙 디렉터리를 **전개하지 않고** 읽는다.
 * ZIP64·중복 이름·경로 탈출·암호화 엔트리·크기 한도를 여기서 판정한다.
 */
export function readZipDirectory(bytes: Uint8Array, limits: ZipLimits = DEFAULT_ZIP_LIMITS): ZipDirectory {
  if (!hasZipSignature(bytes)) {
    throw new ZipFormatError('ZIP 시그니처가 없습니다 (OPC 컨테이너가 아님).', 'INVALID_PACKAGE', 'not-zip');
  }
  const eocd = findEndOfCentralDirectory(bytes);
  if (eocd < 0) {
    throw new ZipFormatError('ZIP 중앙 디렉터리를 찾지 못했습니다 (잘린 파일).', 'INVALID_PACKAGE', 'missing-eocd');
  }
  if (eocd >= 20 && readUint32(bytes, eocd - 20) === ZIP64_END_OF_CENTRAL_DIRECTORY_LOCATOR) {
    throw new ZipFormatError(
      'ZIP64 아카이브는 지원하지 않습니다 (INVALID_PACKAGE).',
      'INVALID_PACKAGE',
      'zip64',
    );
  }
  const entryCount = readUint16(bytes, eocd + 10);
  const directoryBytes = readUint32(bytes, eocd + 12);
  const directoryOffset = readUint32(bytes, eocd + 16);
  const commentBytes = readUint16(bytes, eocd + 20);
  if (entryCount === 0xffff || directoryBytes === 0xffffffff || directoryOffset === 0xffffffff) {
    throw new ZipFormatError(
      'ZIP64 아카이브는 지원하지 않습니다 (INVALID_PACKAGE).',
      'INVALID_PACKAGE',
      'zip64',
    );
  }
  if (entryCount > limits.maxEntries) {
    throw new ZipFormatError(
      `ZIP 엔트리가 너무 많습니다: ${entryCount} > ${limits.maxEntries}`,
      'LIMIT_EXCEEDED',
      'entry-count',
    );
  }
  if (directoryOffset + directoryBytes > bytes.byteLength) {
    throw new ZipFormatError('ZIP 중앙 디렉터리가 파일 범위를 벗어났습니다.', 'INVALID_PACKAGE', 'truncated');
  }

  const entries: ZipEntryInfo[] = [];
  const seen = new Set<string>();
  let totalUncompressed = 0;
  let cursor = directoryOffset;
  for (let index = 0; index < entryCount; index += 1) {
    if (readUint32(bytes, cursor) !== CENTRAL_DIRECTORY_SIGNATURE) {
      throw new ZipFormatError('ZIP 중앙 디렉터리 항목이 손상되었습니다.', 'INVALID_PACKAGE', 'bad-central-entry');
    }
    const versionNeeded = readUint16(bytes, cursor + 6);
    const flags = readUint16(bytes, cursor + 8);
    const compressedBytes = readUint32(bytes, cursor + 20);
    const uncompressedBytes = readUint32(bytes, cursor + 24);
    const nameLength = readUint16(bytes, cursor + 28);
    const extraLength = readUint16(bytes, cursor + 30);
    const commentLength = readUint16(bytes, cursor + 32);
    const name = strFromU8(bytes.subarray(cursor + 46, cursor + 46 + nameLength));
    const extra = bytes.subarray(cursor + 46 + nameLength, cursor + 46 + nameLength + extraLength);

    let hasZip64Extra = false;
    for (let at = 0; at + 4 <= extra.byteLength; ) {
      const headerId = readUint16(extra, at);
      const size = readUint16(extra, at + 2);
      if (headerId === 0x0001) hasZip64Extra = true;
      at += 4 + size;
    }
    if (versionNeeded >= 45 || hasZip64Extra || uncompressedBytes === 0xffffffff || compressedBytes === 0xffffffff) {
      throw new ZipFormatError(
        `ZIP64 엔트리는 지원하지 않습니다: ${name} (INVALID_PACKAGE).`,
        'INVALID_PACKAGE',
        'zip64',
      );
    }
    if (name !== '' && !name.endsWith('/')) {
      assertSafeEntryName(name);
      if (seen.has(name)) {
        throw new ZipFormatError(
          `중복 엔트리 이름입니다: ${name} (INVALID_PACKAGE).`,
          'INVALID_PACKAGE',
          'duplicate-entry',
        );
      }
      seen.add(name);
    }
    if ((flags & 0x1) !== 0) {
      throw new ZipFormatError(
        `암호화된 ZIP 엔트리는 지원하지 않습니다: ${name}`,
        'UNSUPPORTED_FEATURE',
        'encrypted-entry',
      );
    }
    if (!name.endsWith('/')) {
      if (uncompressedBytes > limits.maxEntryBytes) {
        throw new ZipFormatError(
          `엔트리 전개 크기가 한도를 넘습니다: ${name} ${uncompressedBytes} > ${limits.maxEntryBytes}`,
          'LIMIT_EXCEEDED',
          'entry-size',
        );
      }
      totalUncompressed += uncompressedBytes;
      if (totalUncompressed > limits.maxTotalBytes) {
        throw new ZipFormatError(
          `전개 총량이 한도를 넘습니다: ${totalUncompressed} > ${limits.maxTotalBytes}`,
          'LIMIT_EXCEEDED',
          'total-size',
        );
      }
      if (
        uncompressedBytes > 1024 * 1024 &&
        compressedBytes > 0 &&
        uncompressedBytes / compressedBytes > limits.maxCompressionRatio
      ) {
        throw new ZipFormatError(
          `압축률이 비정상입니다(ZIP bomb 의심): ${name} ${Math.round(uncompressedBytes / compressedBytes)}x`,
          'LIMIT_EXCEEDED',
          'compression-ratio',
        );
      }
      entries.push({ name, compressedBytes, uncompressedBytes, versionNeeded, flags });
    }
    cursor += 46 + nameLength + extraLength + commentLength;
  }
  return { entries, zip64: false, commentBytes };
}

/** ZIP 아카이브를 읽는다. ZIP이 아니거나 방어선을 위반하면 `ZipFormatError`. */
export function readZip(bytes: Uint8Array, limits: ZipLimits = DEFAULT_ZIP_LIMITS): ZipReadResult {
  const directory = readZipDirectory(bytes, limits);
  let unzipped: Record<string, Uint8Array>;
  try {
    unzipped = unzipSync(bytes);
  } catch (cause) {
    const detail = cause instanceof Error ? cause.message : String(cause);
    throw new ZipFormatError(`ZIP 중앙 디렉터리를 해석할 수 없습니다: ${detail}`, 'INVALID_PACKAGE', 'inflate');
  }

  const entries: ZipEntry[] = [];
  let total = 0;
  for (const info of directory.entries) {
    const data = unzipped[info.name];
    if (data === undefined) {
      throw new ZipFormatError(`ZIP 엔트리를 전개하지 못했습니다: ${info.name}`, 'INVALID_PACKAGE', 'inflate');
    }
    // 선언 크기와 실제 전개 크기가 다르면 손상이거나 헤더 조작이다.
    if (data.byteLength !== info.uncompressedBytes && info.uncompressedBytes !== 0) {
      throw new ZipFormatError(
        `ZIP 엔트리 크기가 헤더와 다릅니다: ${info.name} (${data.byteLength} ≠ ${info.uncompressedBytes})`,
        'INVALID_PACKAGE',
        'size-mismatch',
      );
    }
    total += data.byteLength;
    if (data.byteLength > limits.maxEntryBytes || total > limits.maxTotalBytes) {
      throw new ZipFormatError(
        `전개 결과가 한도를 넘습니다: ${info.name}`,
        'LIMIT_EXCEEDED',
        'inflated-size',
      );
    }
    entries.push({ name: info.name, data });
  }
  if (entries.length === 0) {
    throw new ZipFormatError('ZIP에 파일 엔트리가 없습니다.', 'INVALID_PACKAGE', 'empty');
  }
  return { entries, names: entries.map((entry) => entry.name) };
}

export interface ZipWriteOptions {
  /** 엔트리 압축 수준(0–9). 기본 6. */
  readonly level?: 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9;
  /** ZIP 타임스탬프 — 같은 입력이 같은 바이트를 만들도록 고정할 때 쓴다. */
  readonly mtime?: Date;
}

/**
 * 엔트리를 ZIP으로 묶는다. 입력 순서를 그대로 유지한다
 * (OPC는 `[Content_Types].xml`을 첫 엔트리로 두는 관례가 있다).
 */
export function writeZip(entries: readonly ZipEntry[], options: ZipWriteOptions = {}): Uint8Array {
  if (entries.length === 0) {
    throw new ZipFormatError('ZIP에 쓸 엔트리가 없습니다.', 'INVALID_PACKAGE', 'empty-write');
  }
  const level = options.level ?? 6;
  const mtime = options.mtime ?? new Date('2026-01-01T00:00:00.000Z');
  const input: Record<string, [Uint8Array, { level: 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9; mtime: Date }]> = {};
  for (const entry of entries) {
    input[entry.name] = [entry.data, { level, mtime }];
  }
  return zipSync(input);
}

/** UTF-8 텍스트 엔트리. */
export function textEntry(name: string, xml: string): ZipEntry {
  return { name, data: strToU8(xml) };
}

/** 엔트리를 UTF-8 문자열로 꺼낸다. */
export function entryText(result: ZipReadResult, name: string): string {
  const found = result.entries.find((entry) => entry.name === name);
  if (found === undefined) {
    throw new ZipFormatError(`ZIP 엔트리가 없습니다: ${name}`, 'INVALID_PACKAGE', 'missing-entry');
  }
  return strFromU8(found.data);
}

/** 엔트리 존재 여부. */
export function hasEntry(result: ZipReadResult, name: string): boolean {
  return result.entries.some((entry) => entry.name === name);
}

