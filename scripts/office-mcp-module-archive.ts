/**
 * R2.0 P1-1 잔여 교정 — 선택 모듈 배포 아카이브(tar.gz) 작성기.
 *
 * 외부 `tar` 명령에 의존하지 않고 POSIX ustar + gzip 을 Node 표준 라이브러리(`node:zlib`)로 만든다.
 * 입력 순서·mtime·mode·uid/gid 를 고정하므로 같은 입력이면 같은 바이트가 나온다(재현 가능한 아카이브).
 *
 *   - 파일 엔트리만 쓴다(디렉터리 엔트리 없음 — GNU tar · bsdtar(Windows/macOS) 모두 상위 디렉터리를 만든다).
 *   - 경로는 ASCII 상대 경로만 허용한다(절대 경로·`..`·100바이트 초과 거부).
 */

import { gzipSync } from 'node:zlib';

export interface ArchiveEntry {
  /** 아카이브 안의 상대 경로(예: `hd2lab-office-mcp-module-2.0.0/manifest.json`). */
  readonly path: string;
  readonly content: Buffer;
  /** 파일 모드(기본 0o644). */
  readonly mode?: number;
}

export interface TarOptions {
  /** 모든 엔트리에 쓸 mtime(초). 기본 0(1970-01-01). */
  readonly mtimeSeconds?: number;
}

const BLOCK_SIZE = 512;
const MAX_NAME_BYTES = 100;

function writeOctal(buffer: Buffer, offset: number, width: number, value: number): void {
  // width-1 자리 8진수 + NUL 종료.
  const text = value.toString(8).padStart(width - 1, '0');
  buffer.write(`${text}\0`, offset, width, 'ascii');
}

function writeField(buffer: Buffer, offset: number, width: number, value: string): void {
  buffer.write(value, offset, width, 'utf8');
}

function buildHeader(entry: ArchiveEntry, mtimeSeconds: number): Buffer {
  const nameBytes = Buffer.byteLength(entry.path, 'utf8');
  if (nameBytes === 0 || nameBytes > MAX_NAME_BYTES) {
    throw new Error(`tar entry path must be 1..${MAX_NAME_BYTES} bytes: ${entry.path}`);
  }
  if (entry.path.startsWith('/') || entry.path.split('/').some((segment) => segment === '..' || segment === '')) {
    throw new Error(`unsafe tar entry path: ${entry.path}`);
  }
  const header = Buffer.alloc(BLOCK_SIZE, 0);
  writeField(header, 0, MAX_NAME_BYTES, entry.path); // name
  writeOctal(header, 100, 8, entry.mode ?? 0o644); // mode
  writeOctal(header, 108, 8, 0); // uid
  writeOctal(header, 116, 8, 0); // gid
  writeOctal(header, 124, 12, entry.content.length); // size
  writeOctal(header, 136, 12, mtimeSeconds); // mtime
  header.fill(0x20, 148, 156); // chksum 자리 공백
  header.write('0', 156, 1, 'ascii'); // typeflag: regular file
  writeField(header, 257, 6, 'ustar\0'); // magic
  writeField(header, 263, 2, '00'); // version

  let checksum = 0;
  for (let index = 0; index < BLOCK_SIZE; index += 1) checksum += header[index]!;
  const checksumText = checksum.toString(8).padStart(6, '0');
  header.write(`${checksumText}\0 `, 148, 8, 'ascii');
  return header;
}

function padToBlock(length: number): number {
  const remainder = length % BLOCK_SIZE;
  return remainder === 0 ? 0 : BLOCK_SIZE - remainder;
}

/** ustar tar 버퍼(비압축). */
export function createTar(entries: readonly ArchiveEntry[], options: TarOptions = {}): Buffer {
  const mtimeSeconds = Math.max(0, Math.trunc(options.mtimeSeconds ?? 0));
  const chunks: Buffer[] = [];
  for (const entry of entries) {
    chunks.push(buildHeader(entry, mtimeSeconds));
    chunks.push(entry.content);
    const padding = padToBlock(entry.content.length);
    if (padding > 0) chunks.push(Buffer.alloc(padding, 0));
  }
  chunks.push(Buffer.alloc(BLOCK_SIZE * 2, 0)); // end-of-archive marker
  return Buffer.concat(chunks);
}

/** gzip 압축 tar.gz 버퍼 — 같은 입력이면 같은 바이트(zlib gzip 헤더 mtime 없음). */
export function createTarGz(entries: readonly ArchiveEntry[], options: TarOptions = {}): Buffer {
  const tar = createTar(entries, options);
  const gz = gzipSync(tar, { level: 9 });
  // gzip 헤더 MTIME(4·5·6·7 바이트)을 0 으로 고정한다(재현 가능).
  gz.writeUInt32LE(0, 4);
  return gz;
}
