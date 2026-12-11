/**
 * ZIP(OPC 컨테이너) 읽기/쓰기 — `fflate`(MIT) 위의 얇은 래퍼.
 *
 * 브라우저와 Node가 같은 `Uint8Array` 경계를 쓴다. `node:zlib`·Buffer·fs 비의존.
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

export class ZipFormatError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ZipFormatError';
  }
}

const LOCAL_FILE_SIGNATURE = 0x04034b50;
const END_OF_CENTRAL_DIRECTORY = 0x06054b50;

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

/** ZIP 아카이브를 읽는다. ZIP이 아니면 `ZipFormatError`. */
export function readZip(bytes: Uint8Array): ZipReadResult {
  if (!hasZipSignature(bytes)) {
    throw new ZipFormatError('ZIP 시그니처가 없습니다 (OPC 컨테이너가 아님).');
  }
  let unzipped: Record<string, Uint8Array>;
  try {
    unzipped = unzipSync(bytes);
  } catch (cause) {
    const detail = cause instanceof Error ? cause.message : String(cause);
    throw new ZipFormatError(`ZIP 중앙 디렉터리를 해석할 수 없습니다: ${detail}`);
  }

  const entries: ZipEntry[] = [];
  for (const [name, data] of Object.entries(unzipped)) {
    // fflate는 디렉터리 엔트리를 이름만 있는 빈 항목으로 돌려준다.
    if (name.endsWith('/')) continue;
    entries.push({ name, data });
  }
  if (entries.length === 0) {
    throw new ZipFormatError('ZIP에 파일 엔트리가 없습니다.');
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
    throw new ZipFormatError('ZIP에 쓸 엔트리가 없습니다.');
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
    throw new ZipFormatError(`ZIP 엔트리가 없습니다: ${name}`);
  }
  return strFromU8(found.data);
}

/** 엔트리 존재 여부. */
export function hasEntry(result: ZipReadResult, name: string): boolean {
  return result.entries.some((entry) => entry.name === name);
}
