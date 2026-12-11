/**
 * OPC 계층 — 구조·결정론·안전성.
 *
 * 여기서 고정하는 것:
 *  - 파트 페이로드는 재패키징해도 바이트 동일하다(컨테이너만 다시 만든다).
 *  - 같은 입력은 같은 출력을 낸다(고정 mtime·정렬·압축 레벨) → 런타임 간 동등성의 전제.
 *  - ZIP 엔트리 이름은 열기 전에 검증한다(경로 탈출 거부).
 *  - 자원 한도를 넘으면 `LIMIT_EXCEEDED`로 열기를 거부한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  OoxmlPackage,
  buildManifest,
  diffManifests,
  resolveTarget,
  unzipMap,
  unzipParts,
  validatePackage,
  zipParts,
  PackageError,
} from '@pkpilot0026/opc';
import { sha256Hex } from '@pkpilot0026/core';

const PPTX = new Uint8Array(readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))));
const DOCX = new Uint8Array(readFileSync(fileURLToPath(new URL('../../../fixtures/docx/complex-report.docx', import.meta.url))));

describe('OPC 패키지 구조', () => {
  it('복합 PPTX: 61파트·관계 dangling 0·미등록 콘텐츠 타입 0·비정상 XML 0', () => {
    const pkg = OoxmlPackage.open(PPTX);
    const validation = validatePackage(pkg);
    expect(validation.ok).toBe(true);
    expect(validation.errors).toEqual([]);
    expect(validation.stats).toMatchObject({
      parts: 61,
      relationships: 57,
      externalRelationships: 0,
      danglingRelationships: [],
      partsWithoutContentType: [],
      xmlNotWellFormed: [],
    });
    expect(pkg.detectFormat()).toBe('pptx');
    expect(pkg.mainDocumentPart()).toBe('ppt/presentation.xml');
  });

  it('복합 DOCX: 23파트, 본문 파트를 관계로 찾는다', () => {
    const pkg = OoxmlPackage.open(DOCX);
    expect(validatePackage(pkg).ok).toBe(true);
    expect(pkg.size).toBe(23);
    expect(pkg.detectFormat()).toBe('docx');
    expect(pkg.mainDocumentPart()).toBe('word/document.xml');
  });

  it('재패키징해도 파트 페이로드는 61/61 바이트 동일하다', () => {
    const pkg = OoxmlPackage.open(PPTX);
    const before = buildManifest(unzipMap(PPTX));
    const after = buildManifest(unzipMap(pkg.save()));
    expect(diffManifests(before, after)).toMatchObject({
      added: [],
      removed: [],
      changed: [],
      identicalPayload: true,
    });
    expect(after).toHaveLength(61);
  });

  it('같은 입력은 같은 바이트를 낸다(결정론)', () => {
    const first = OoxmlPackage.open(PPTX).save();
    const second = OoxmlPackage.open(PPTX).save();
    expect(sha256Hex(first)).toBe(sha256Hex(second));
    // 입력 순서를 뒤집어도 결과는 같다.
    const entries = unzipParts(PPTX).slice().reverse();
    expect(sha256Hex(zipParts(entries))).toBe(sha256Hex(first));
    // [Content_Types].xml이 첫 엔트리다(OPC 관례).
    expect(unzipParts(first)[0]!.name).toBe('[Content_Types].xml');
  });
});

describe('OPC 안전성', () => {
  it('경로 탈출 엔트리는 열기를 거부한다', () => {
    const malicious = zipSync({ '../evil.xml': new Uint8Array([1, 2, 3]) });
    expect(() => unzipParts(malicious)).toThrow(PackageError);
    try {
      unzipParts(malicious);
    } catch (error) {
      expect((error as PackageError).code).toBe('INVALID_PACKAGE');
    }
  });

  it('[Content_Types].xml이 없으면 INVALID_PACKAGE', () => {
    const bare = zipSync({ 'foo.txt': new Uint8Array([1]) });
    expect(() => OoxmlPackage.open(bare)).toThrow(/Content_Types/);
  });

  it('자원 한도를 넘으면 LIMIT_EXCEEDED로 거부한다', () => {
    try {
      OoxmlPackage.open(PPTX, { limits: { maxParts: 5, maxPartBytes: 1e9, maxTotalBytes: 1e9, timeoutMs: 1000 } });
      throw new Error('거부되었어야 한다');
    } catch (error) {
      expect(error).toBeInstanceOf(PackageError);
      expect((error as PackageError).code).toBe('LIMIT_EXCEEDED');
    }
  });

  it('관계 Target 해석: 상대·절대·상위 경로·External', () => {
    const slides = OoxmlPackage.open(PPTX);
    const rels = slides.relationshipsOf('ppt/slides/slide1.xml');
    const layout = rels.find((rel) => rel.type.endsWith('/slideLayout'));
    expect(layout).toBeDefined();
    expect(resolveTarget('ppt/slides/slide1.xml', layout!)).toMatch(/^ppt\/slideLayouts\/slideLayout\d+\.xml$/);
    expect(
      resolveTarget('ppt/presentation.xml', {
        id: 'rId1',
        type: 'x',
        target: '/ppt/theme/theme1.xml',
        targetMode: 'Internal',
      }),
    ).toBe('ppt/theme/theme1.xml');
    expect(
      resolveTarget('ppt/slides/slide1.xml', {
        id: 'rId9',
        type: 'x',
        target: 'https://example.com/a.png',
        targetMode: 'External',
      }),
    ).toBeNull();
  });
});
