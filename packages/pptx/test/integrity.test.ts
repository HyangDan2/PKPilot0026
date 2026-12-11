/**
 * A108 — 패키지 무결성 검증 · A104 실패 경로.
 *
 * 손상·비정상 입력은 `INVALID_PACKAGE`로 거부하고, 편집 실패는 원본 바이트를 바꾸지
 * 않는다. 매크로·전자서명은 식별만 하고 보존하며, **암호화된 패키지는 보존 편집이
 * 불가능하므로 열기 단계에서 거부**한다(WO-0004A A408 — 성공으로 보고하지 않는다).
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { OoxmlPackage, partText, textBytes, unzipMap, zipParts } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const DOCX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/docx/complex-report.docx', import.meta.url))),
);

function rebuild(mutate: (parts: Map<string, Uint8Array>) => void): Uint8Array {
  const parts = unzipMap(INPUT);
  mutate(parts);
  return zipParts([...parts.entries()].map(([name, data]) => ({ name, data })));
}

describe('열기 — 비정상 패키지 거부', () => {
  it('잘린 ZIP은 INVALID_PACKAGE', () => {
    expect(() => PptxDocument.open(INPUT.slice(0, Math.floor(INPUT.length / 2)))).toThrowError(/ZIP|패키지|깨/);
  });

  it('빈 입력은 INVALID_PACKAGE', () => {
    expect(() => PptxDocument.open(new Uint8Array())).toThrowError(/빈 입력/);
  });

  it('[Content_Types].xml이 없으면 INVALID_PACKAGE', () => {
    const bytes = rebuild((parts) => parts.delete('[Content_Types].xml'));
    expect(() => PptxDocument.open(bytes)).toThrowError(/\[Content_Types\]/);
  });

  it('PPTX가 아닌 OPC(DOCX)는 INVALID_PACKAGE', () => {
    expect(() => PptxDocument.open(DOCX)).toThrowError(/PPTX가 아니다/);
  });

  it('댕글링 관계가 있으면 열기 검증에서 거부된다', () => {
    const bytes = rebuild((parts) => {
      const relsPart = 'ppt/_rels/presentation.xml.rels';
      const xml = partText(parts.get(relsPart)!);
      parts.set(
        relsPart,
        textBytes(
          xml.replace(
            '</Relationships>',
            '<Relationship Id="rId999" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/missing.xml"/></Relationships>',
          ),
        ),
      );
    });
    expect(() => PptxDocument.open(bytes)).toThrowError(/DANGLING_RELATIONSHIP/);
  });

  it('관계 Id 중복은 구조 검증에서 잡는다', () => {
    const bytes = rebuild((parts) => {
      const relsPart = 'ppt/_rels/presentation.xml.rels';
      const xml = partText(parts.get(relsPart)!);
      const first = /<Relationship\b[^>]*\/>/.exec(xml)![0];
      parts.set(relsPart, textBytes(xml.replace('</Relationships>', `${first}</Relationships>`)));
    });
    const pkg = OoxmlPackage.open(bytes);
    const validation = pkg.validate();
    expect(validation.ok).toBe(false);
    expect(validation.stats.duplicateRelationshipIds.length).toBe(1);
    expect(validation.errors.some((error) => error.startsWith('DUPLICATE_RELATIONSHIP_ID'))).toBe(true);
  });

  it('정상 덱은 경고·오류 없이 통과하고 위험 요소가 없다', () => {
    const doc = PptxDocument.open(INPUT);
    const validation = doc.validate();
    expect(validation.ok).toBe(true);
    expect(validation.errors).toEqual([]);
    expect(validation.warnings).toEqual([]);
    expect(validation.stats.macroParts).toEqual([]);
    expect(validation.stats.encrypted).toBe(false);
    expect(validation.stats.externalRelationships).toBe(0);
  });
});

describe('위험 요소 식별 — 보존하고 보고한다', () => {
  it('매크로 파트는 실행하지 않고 식별만 한다', () => {
    const bytes = rebuild((parts) => {
      parts.set('ppt/vbaProject.bin', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]));
    });
    const pkg = OoxmlPackage.open(bytes);
    pkg.ensureContentType('ppt/vbaProject.bin', 'application/vnd.ms-office.vbaProject');
    const doc = PptxDocument.open(pkg.save());
    expect(doc.validate().ok).toBe(true);
    expect(doc.validate().stats.macroParts).toEqual(['ppt/vbaProject.bin']);
    const macro = doc.unsupportedFeatures().find((entry) => entry.feature === 'macro.vbaProject');
    expect(macro?.action).toBe('preserved');
    expect(doc.save()).toEqual(pkg.save());
  });

  it('암호화 컨테이너 파트는 열기 단계에서 거부한다(문서 무변경)', () => {
    const bytes = rebuild((parts) => {
      parts.set('EncryptedPackage', new Uint8Array([1, 2, 3]));
    });
    const pkg = OoxmlPackage.open(bytes);
    pkg.ensureContentType('EncryptedPackage', 'application/vnd.ms-office.encryptedPackage');
    const sealed = pkg.save();
    expect(pkg.validate().stats.encrypted).toBe(true);
    // 보존 편집이 불가능한 입력은 세션을 주지 않는다 — "열림 + 차단됨"은 성공으로 오해된다.
    let thrown: unknown;
    try {
      PptxDocument.open(sealed);
    } catch (error) {
      thrown = error;
    }
    expect(thrown).toBeDefined();
    expect((thrown as { code?: string }).code).toBe('UNSUPPORTED_FEATURE');
    expect(unzipMap(sealed).get('EncryptedPackage')).toEqual(new Uint8Array([1, 2, 3]));
  });
});

describe('편집 실패 — 문서 무변경', () => {
  it('대상 없음·모호함·스키마 위반·표현 불가 값 뒤에도 export는 원본과 같다', async () => {
    const doc = PptxDocument.open(INPUT);
    const failures = [
      doc.replaceText({ find: '', replace: 'x' }),
      doc.setText({ slideIndex: 0, paragraphIndex: 0, runIndex: 0, text: 'x' } as never),
      doc.setText({ slideIndex: 1, paragraphIndex: 7, runIndex: 0, text: 'x' }),
    ];
    expect(failures.every((result) => !result.ok)).toBe(true);
    const none = doc.replaceText({ find: '없는 문자열zzz', replace: 'x' });
    expect(none.ok).toBe(true);
    if (none.ok) expect(none.meta.changedParts).toEqual([]);
    const out = await doc.export();
    expect(out.length).toBe(INPUT.length);
    expect(Array.from(out)).toEqual(Array.from(INPUT));
    expect(doc.validate().ok).toBe(true);
  });
});
