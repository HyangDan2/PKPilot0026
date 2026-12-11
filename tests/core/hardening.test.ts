/**
 * WO-0004A — 비정상 입력 방어 하드닝 검증 (A406~A408).
 *
 * | 요구 | 이 파일의 검사 |
 * | --- | --- |
 * | 손상 문서 처리 | 잘린 ZIP·콘텐츠 타입 누락·깨진 XML·dangling/중복 관계 → INVALID_PACKAGE |
 * | 미지원 기능 처리 | 암호화된 OOXML → UNSUPPORTED_FEATURE(열기 거부), 매크로·서명은 식별만 |
 * | ZIP 확장 한도 | 선언된 전개 크기로 사전 검사 → LIMIT_EXCEEDED (전개 전) |
 * | XML 자원 한도 | DOCTYPE/ENTITY·깊이·크기·요소 수 위반 거부 |
 * | 경로 검증 | `../` 엔트리 거부 |
 * | Fuzz | 무작위 변이 입력은 열리거나 구조화 오류로 끝난다(크래시·거짓 성공 없음) |
 * | 오류 시 무변경 | 실패한 명령·트랜잭션 뒤 export는 원본과 바이트 동일 |
 */
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { DEFAULT_EXECUTION_LIMITS } from '@pkpilot0026/contracts';
import { DocxDocument } from '@pkpilot0026/docx';
import {
  OoxmlPackage,
  PackageError,
  buildManifest,
  diffManifests,
  inspectZipEntries,
  readZipDirectory,
  scanXmlResources,
  unzipMap,
} from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(new URL(`../../fixtures/${path}`, import.meta.url)));

const PPTX = fixture('pptx/complex-deck.pptx');
const DOCX = fixture('docx/complex-report.docx');

function codeOf(run: () => unknown): string {
  try {
    run();
    return 'NO_ERROR';
  } catch (error) {
    if (error instanceof PackageError) return error.code;
    return `UNSTRUCTURED:${error instanceof Error ? error.message : String(error)}`;
  }
}

describe('A406 — 손상 문서는 구조화 오류로 거부한다', () => {
  const cases: Array<[string, string, () => unknown]> = [
    ['truncated.pptx', 'INVALID_PACKAGE', () => PptxDocument.open(fixture('corrupt/truncated.pptx'))],
    ['bad-xml.pptx', 'INVALID_PACKAGE', () => PptxDocument.open(fixture('corrupt/bad-xml.pptx'))],
    ['path-traversal.pptx', 'INVALID_PACKAGE', () => PptxDocument.open(fixture('corrupt/path-traversal.pptx'))],
    [
      'missing-content-types.docx',
      'INVALID_PACKAGE',
      () => DocxDocument.open(fixture('corrupt/missing-content-types.docx')),
    ],
    [
      'dangling-relationship.docx',
      'INVALID_PACKAGE',
      () => DocxDocument.open(fixture('corrupt/dangling-relationship.docx')),
    ],
    [
      'duplicate-relationship-id.docx',
      'INVALID_PACKAGE',
      () => DocxDocument.open(fixture('corrupt/duplicate-relationship-id.docx')),
    ],
    ['xxe.docx', 'INVALID_PACKAGE', () => DocxDocument.open(fixture('corrupt/xxe.docx'))],
    ['encrypted-stub.docx', 'UNSUPPORTED_FEATURE', () => DocxDocument.open(fixture('corrupt/encrypted-stub.docx'))],
  ];

  for (const [name, code, open] of cases) {
    it(`${name} → ${code}`, () => {
      expect(codeOf(open)).toBe(code);
    });
  }

  it('거부해도 입력 바이트는 그대로다(파일을 쓰지 않는다)', () => {
    const before = fixture('corrupt/bad-xml.pptx');
    const copy = before.slice();
    expect(codeOf(() => PptxDocument.open(before))).toBe('INVALID_PACKAGE');
    expect(before).toEqual(copy);
  });

  it('외부 엔티티(XXE)는 DOCTYPE 단계에서 막는다', () => {
    let message = '';
    try {
      DocxDocument.open(fixture('corrupt/xxe.docx'));
    } catch (error) {
      message = error instanceof Error ? error.message : '';
    }
    expect(message).toContain('DOCTYPE');
  });

  it('빈 입력·1바이트·중앙 디렉터리 없는 입력은 INVALID_PACKAGE', () => {
    expect(codeOf(() => PptxDocument.open(new Uint8Array()))).toBe('INVALID_PACKAGE');
    expect(codeOf(() => PptxDocument.open(new Uint8Array([0x50])))).toBe('INVALID_PACKAGE');
    expect(codeOf(() => PptxDocument.open(new Uint8Array(22)))).toBe('INVALID_PACKAGE');
  });
});

describe('A407 — ZIP 확장 한도', () => {
  it('ZIP Bomb은 선언된 전개 크기로 전개 전에 거부한다', () => {
    const bomb = fixture('corrupt/zip-bomb.pptx');
    const limits = { ...DEFAULT_EXECUTION_LIMITS, maxPartBytes: 1024 * 1024 };
    let error: PackageError | null = null;
    try {
      inspectZipEntries(bomb, limits);
    } catch (caught) {
      error = caught as PackageError;
    }
    expect(error?.code).toBe('LIMIT_EXCEEDED');
    // 압축 파일은 36KB지만 선언된 전개 크기(8MB)로 걸린다 — 전개 전 검사 증거.
    expect(bomb.length).toBeLessThan(200 * 1024);
    expect(error?.message).toContain(String(8 * 1024 * 1024));
    expect(codeOf(() => PptxDocument.open(bomb, { limits }))).toBe('LIMIT_EXCEEDED');
  });

  it('기본 한도 안에서는 같은 파일이 열린다(한도는 정책값)', async () => {
    const opened = PptxDocument.open(fixture('corrupt/zip-bomb.pptx'));
    expect(opened.slides()).toHaveLength(1);
  });

  it('중앙 디렉터리를 읽어 엔트리 수·크기를 노출한다', () => {
    const directory = readZipDirectory(PPTX);
    expect(directory.length).toBe(unzipMap(PPTX).size);
    expect(directory.every((entry) => entry.uncompressedSize >= 0)).toBe(true);
  });

  it('파트 수 한도를 넘으면 LIMIT_EXCEEDED', () => {
    expect(
      codeOf(() => inspectZipEntries(PPTX, { ...DEFAULT_EXECUTION_LIMITS, maxParts: 3 })),
    ).toBe('LIMIT_EXCEEDED');
  });
});

describe('A407 — XML 자원 한도', () => {
  it('DOCTYPE·ENTITY 선언을 위반으로 보고한다', () => {
    const kinds = scanXmlResources(
      '<?xml version="1.0"?><!DOCTYPE a [<!ENTITY x SYSTEM "http://127.0.0.1/leak">]><a>&x;</a>',
    ).map((violation) => violation.kind);
    expect(kinds).toContain('doctype');
    expect(kinds).toContain('entity');
  });

  it('깊이·요소 수·크기 한도를 넘으면 위반을 돌려준다', () => {
    const deep = `${'<a>'.repeat(20)}${'</a>'.repeat(20)}`;
    expect(scanXmlResources(deep, { maxCharacters: 1e6, maxDepth: 8, maxElements: 1e6 })).toEqual([
      expect.objectContaining({ kind: 'depth', observed: 20, allowed: 8 }),
    ]);
    expect(scanXmlResources('<a><b/></a>', { maxCharacters: 1e6, maxDepth: 8, maxElements: 1 })).toEqual([
      expect.objectContaining({ kind: 'elements' }),
    ]);
    expect(scanXmlResources('<a/>', { maxCharacters: 2, maxDepth: 8, maxElements: 10 })).toEqual([
      expect.objectContaining({ kind: 'size' }),
    ]);
    expect(scanXmlResources('<a><b/></a>')).toEqual([]);
  });

  it('실제 문서의 XML은 기본 한도를 통과한다', () => {
    for (const [name, data] of unzipMap(PPTX)) {
      if (!name.endsWith('.xml') && !name.endsWith('.rels')) continue;
      const text = new TextDecoder().decode(data);
      expect(scanXmlResources(text), name).toEqual([]);
    }
  });
});

describe('Fuzz — 무작위 변이는 열리거나 구조화 오류로 끝난다', () => {
  function mulberry32(seed: number): () => number {
    let state = seed >>> 0;
    return () => {
      state = (state + 0x6d2b79f5) >>> 0;
      let t = state;
      t = Math.imul(t ^ (t >>> 15), t | 1);
      t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }

  const allowed = new Set(['INVALID_PACKAGE', 'LIMIT_EXCEEDED', 'UNSUPPORTED_FEATURE']);

  it('변이 40종: 크래시 없음·거짓 성공 없음·입력 불변', async () => {
    const outcomes = new Map<string, number>();
    for (let seed = 1; seed <= 40; seed++) {
      const random = mulberry32(seed);
      const mutated = PPTX.slice();
      const flips = 1 + Math.floor(random() * 8);
      for (let index = 0; index < flips; index++) {
        const offset = Math.floor(random() * mutated.length);
        mutated[offset] = Math.floor(random() * 256);
      }
      const snapshot = mutated.slice();
      let opened: PptxDocument | null = null;
      try {
        opened = PptxDocument.open(mutated);
      } catch (error) {
        const code = error instanceof PackageError ? error.code : 'UNSTRUCTURED';
        expect(allowed.has(code), `seed ${seed}: ${code}`).toBe(true);
        outcomes.set(`throw:${code}`, (outcomes.get(`throw:${code}`) ?? 0) + 1);
      }
      if (opened) {
        // 열렸다면 정상 문서다 — no-op export는 입력과 같아야 하고(거짓 성공 금지),
        // 구조 검증도 통과해야 한다.
        expect(opened.inspect().validation.ok, `seed ${seed}`).toBe(true);
        const out = await opened.export();
        expect(out, `seed ${seed}`).toEqual(mutated);
        outcomes.set('opened', (outcomes.get('opened') ?? 0) + 1);
      }
      expect(mutated, `seed ${seed}`).toEqual(snapshot);
    }
    // 최소한 손상 케이스가 실제로 생겼는지 확인한다(전부 열리면 픽스처가 약한 것).
    expect([...outcomes.keys()].some((key) => key.startsWith('throw:'))).toBe(true);
  }, 120_000);

  it('ZIP이 아닌 무작위 바이트는 INVALID_PACKAGE', () => {
    const random = mulberry32(7);
    for (let round = 0; round < 10; round++) {
      const bytes = new Uint8Array(512 + Math.floor(random() * 2048));
      for (let index = 0; index < bytes.length; index++) bytes[index] = Math.floor(random() * 256);
      expect(codeOf(() => PptxDocument.open(bytes))).toBe('INVALID_PACKAGE');
    }
  });
});

describe('A405 — 실패·abort 뒤 문서 무변경', () => {
  it('실패한 명령 여러 개 뒤 export는 원본과 바이트 동일', async () => {
    const doc = PptxDocument.open(PPTX);
    doc.setText({ slideIndex: 99, paragraphIndex: 0, runIndex: 0, text: 'x' });
    doc.replaceText({ find: '', replace: 'x' });
    doc.setShapeGeometry({ slideIndex: 1, shapeId: '9999', cx: 1 });
    const out = await doc.export();
    expect(out).toEqual(PPTX);
  });

  it('트랜잭션 abort는 시작 매니페스트로 되돌린다', async () => {
    const doc = PptxDocument.open(PPTX);
    const baseline = buildManifest(unzipMap(PPTX));
    const begin = await doc.execute({ functionId: 'pptx.transaction.begin', request: {} });
    expect(begin.ok).toBe(true);
    if (!begin.ok) return;
    const transactionId = (begin.value as { transactionId: string }).transactionId;
    const applied = await doc.execute({
      functionId: 'pptx.transaction.apply',
      request: {
        transactionId,
        operationId: 'abort-check',
        functionId: 'pptx.notes.setText',
        request: { slideIndex: 1, text: 'abort' },
      },
    });
    expect(applied.ok).toBe(true);
    const aborted = await doc.execute({ functionId: 'pptx.transaction.abort', request: { transactionId } });
    expect(aborted.ok).toBe(true);
    expect(diffManifests(baseline, buildManifest(unzipMap(doc.save()))).changed).toEqual([]);
    expect(await doc.export()).toEqual(PPTX);
  });
});

describe('A408 — 매크로·전자서명·외부 관계 식별', () => {
  it('매크로는 실행하지 않고 파트로 식별하며 보존한다', async () => {
    const macro = fixture('pptx/golden/16-macro-flagged.pptx');
    const doc = PptxDocument.open(macro);
    expect(doc.validate().stats.macroParts).toEqual(['ppt/vbaProject.bin']);
    expect(doc.unsupportedFeatures().find((entry) => entry.feature === 'macro.vbaProject')?.action).toBe('preserved');
    const run = doc.findRuns('', { exact: false }).find((candidate) => candidate.text.trim().length >= 3)!;
    doc.setText({ ...run, text: 'macro preserved', expectedText: run.text });
    const out = await doc.export();
    expect(unzipMap(out).get('ppt/vbaProject.bin')).toEqual(unzipMap(macro).get('ppt/vbaProject.bin'));
  });

  it('전자서명 파트는 식별하고 편집에서 건드리지 않는다', async () => {
    const pkg = OoxmlPackage.open(PPTX);
    pkg.setPart(
      '_xmlsignatures/origin.sigs',
      new TextEncoder().encode(
        '<SignatureOrigin xmlns="http://schemas.openxmlformats.org/package/2006/digital-signature"/>',
      ),
      'application/vnd.openxmlformats-package.digital-signature-origin',
    );
    pkg.setPart(
      '_xmlsignatures/_rels/origin.sigs.rels',
      new TextEncoder().encode(
        '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
      ),
      'application/vnd.openxmlformats-package.relationships+xml',
    );
    const signed = pkg.save();
    const doc = PptxDocument.open(signed);
    expect(doc.validate().stats.signatureParts).toEqual(
      expect.arrayContaining(['_xmlsignatures/origin.sigs']),
    );
    const run = doc.findRuns('', { exact: false }).find((candidate) => candidate.text.trim().length >= 3)!;
    doc.setText({ ...run, text: 'signed edit', expectedText: run.text });
    const out = await doc.export();
    expect(unzipMap(out).get('_xmlsignatures/origin.sigs')).toEqual(
      unzipMap(signed).get('_xmlsignatures/origin.sigs'),
    );
  });

  it('외부 관계는 식별만 하고 내용을 가져오지 않는다', () => {
    const doc = PptxDocument.open(fixture('pptx/golden/13-hyperlinks.pptx'));
    const stats = doc.validate().stats;
    expect(stats.externalRelationships).toBeGreaterThan(0);
    // 외부 대상은 파트가 아니다 — 패키지에 다운로드된 흔적이 없어야 한다.
    expect(unzipMap(fixture('pptx/golden/13-hyperlinks.pptx')).size).toBe(stats.parts);
  });
});
