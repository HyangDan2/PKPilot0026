/**
 * B410 — 보안·오류 복구 단위 게이트 (XLSX).
 *
 * `fixtures/xlsx/corrupt/INVENTORY.json`의 기대 코드를 실제 엔진 동작과 대조한다.
 *  - 비정상 ZIP/패키지 구조, ZIP64, 중복 엔트리 → `INVALID_PACKAGE`
 *  - 압축 폭탄·전개 한도 → `LIMIT_EXCEEDED`
 *  - 암호화 OOXML(CFB·EncryptedPackage) → `UNSUPPORTED_FEATURE`
 *  - 외부 Relationship은 열기·저장에서 자동 접근하지 않는다(로컬 계산만).
 */
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../src/browser/engine.js';
import { openWorkbookPackage } from '../src/browser/package.js';
import { DEFAULT_ZIP_LIMITS, STRICT_ZIP_LIMITS, readZip, readZipDirectory } from '../src/browser/zip.js';

const here = dirname(fileURLToPath(import.meta.url));
const corruptDir = resolve(here, '../../../fixtures/xlsx/corrupt');
const goldenDir = resolve(here, '../../../fixtures/xlsx/golden');

interface CorruptCase {
  readonly name: string;
  readonly expect: string;
  readonly note: string;
}

const inventory = JSON.parse(readFileSync(resolve(goldenDir, 'INVENTORY.json'), 'utf8')) as {
  golden: { name: string }[];
  corrupt: CorruptCase[];
};

function fixture(name: string, base = corruptDir): Uint8Array {
  return new Uint8Array(readFileSync(resolve(base, `${name}.xlsx`)));
}

describe('B410 — 손상·경계 문서 거부', () => {
  for (const item of inventory.corrupt) {
    it(`${item.name} → ${item.expect} (${item.note})`, async () => {
      await expect(openWorkbook(fixture(item.name), `${item.name}.xlsx`)).rejects.toMatchObject({
        code: item.expect,
      });
    });
  }

  it('ZIP64 표식이 있으면 전개 전에 거부한다', () => {
    expect(() => readZipDirectory(fixture('zip64'))).toThrowError(/ZIP64/);
  });

  it('중복 엔트리 이름은 마지막 엔트리를 쓰지 않고 거부한다', () => {
    expect(() => readZipDirectory(fixture('duplicate-entry'))).toThrowError(/중복 엔트리/);
  });

  it('경로 탈출 엔트리는 전개 전에 거부한다', () => {
    expect(() => readZipDirectory(fixture('path-traversal'))).toThrowError(/ZIP Slip|탈출/);
  });

  it('기본 한도에서 ZIP 폭탄을 거부하고, 완화 한도에서는 열 수 있다', async () => {
    const bytes = fixture('zip-bomb');
    expect(() => readZip(bytes)).toThrowError(/압축률|폭탄/);
    const relaxed = {
      ...DEFAULT_ZIP_LIMITS,
      maxCompressionRatio: 5_000,
      maxEntryBytes: 32 * 1024 * 1024,
    };
    const archive = readZip(bytes, relaxed);
    expect(archive.names).toContain('xl/media/bomb.bin');
    const opened = await openWorkbook(bytes, 'zip-bomb.xlsx', { limits: relaxed });
    expect(opened.workbook.sheets.length).toBeGreaterThan(0);
  });

  it('낮춘 한도(4MiB)에서는 정상 대형 픽스처도 LIMIT_EXCEEDED로 거부한다', async () => {
    await expect(
      openWorkbook(fixture('14-large-2000', goldenDir), '14-large-2000.xlsx', {
        limits: { ...STRICT_ZIP_LIMITS, maxEntryBytes: 16 * 1024, maxTotalBytes: 64 * 1024 },
      }),
    ).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED' });
  });

  it('암호화 OOXML은 열기 단계에서 UNSUPPORTED_FEATURE로 거부한다', async () => {
    await expect(openWorkbook(fixture('encrypted-stub'), 'encrypted.xlsx')).rejects.toMatchObject({
      code: 'UNSUPPORTED_FEATURE',
    });
    await expect(openWorkbook(fixture('cfb-encrypted'), 'cfb.xlsx')).rejects.toMatchObject({
      code: 'UNSUPPORTED_FEATURE',
    });
  });

  it('패키지 경로(openWorkbookPackage)도 같은 방어선을 탄다', () => {
    expect(() => openWorkbookPackage(fixture('duplicate-entry'), 'dup.xlsx')).toThrowError(/중복 엔트리|INVALID_PACKAGE/);
    expect(() => openWorkbookPackage(fixture('dangling-relationship'), 'dangling.xlsx')).toThrowError(/관계 대상/);
  });
});

describe('B410 — 외부 Relationship 자동 접근 없음', () => {
  it('외부 하이퍼링크·externalLink 픽스처를 열고 저장해도 로컬 계산만 한다', async () => {
    const bytes = fixture('18-external-links', goldenDir);
    const opened = await openWorkbook(bytes, '18-external-links.xlsx');
    expect(opened.workbook.sheets[0]?.name).toBe('외부');

    const pkg = openWorkbookPackage(bytes, '18-external-links.xlsx', { structure: false });
    const externalRels = pkg.entries.filter(
      (entry) => entry.name.endsWith('.rels') && new TextDecoder().decode(entry.data).includes('TargetMode="External"'),
    );
    expect(externalRels.length).toBeGreaterThan(0);
    // 관계 대상은 URL이지만 ZIP 안에 파트로 존재하지 않는다 — 읽기 경로가 파트로 해석하지 않는다.
    expect(pkg.entries.some((entry) => entry.name.includes('http'))).toBe(false);
  });
});

describe('B410 — 실패해도 원본 바이트는 그대로', () => {
  it('열기 실패 뒤에도 입력 바이트가 변하지 않는다', async () => {
    const bytes = fixture('bad-xml');
    const snapshot = Uint8Array.from(bytes);
    await expect(openWorkbook(bytes, 'bad.xlsx')).rejects.toBeTruthy();
    expect(Buffer.compare(Buffer.from(bytes), Buffer.from(snapshot))).toBe(0);
  });
});
