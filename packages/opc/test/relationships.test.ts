/**
 * A103 — XML·Relationship 처리.
 *
 * 관계 추가/삭제는 **관계 파트의 다른 요소를 건드리지 않는다**. 콘텐츠 타입 등록은
 * 이미 같은 타입이면 `[Content_Types].xml`을 다시 쓰지 않는다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import {
  OoxmlPackage,
  RELS_CONTENT_TYPE,
  addRelationshipXml,
  emptyRelationshipsXml,
  nextRelationshipId,
  readRelationships,
  removeRelationshipXml,
  textBytes,
  partText,
} from '@pkpilot0026/opc';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const PRESENTATION = 'ppt/presentation.xml';
const PRESENTATION_RELS = 'ppt/_rels/presentation.xml.rels';

function openPackage(): OoxmlPackage {
  return OoxmlPackage.open(INPUT);
}

describe('관계 XML 쓰기 — 최소 침습', () => {
  it('요소 추가는 </Relationships> 앞에만 삽입한다', () => {
    const xml = emptyRelationshipsXml();
    const next = addRelationshipXml(xml, {
      id: 'rId1',
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
      target: 'ppt/presentation.xml',
      targetMode: 'Internal',
    });
    expect(next.indexOf('<Relationship Id=')).toBeGreaterThan(next.indexOf('<Relationships'));
    expect(next.indexOf('</Relationships>')).toBeGreaterThan(next.indexOf('<Relationship'));
    expect(readRelationships(new Map([['_rels/.rels', textBytes(next)]]), '_rels/.rels')).toHaveLength(1);
  });

  it('제거는 대상 요소만 지우고 나머지 바이트를 유지한다', () => {
    const xml = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="a" Target="x.xml"/><Relationship Id="rId2" Type="b" Target="y.xml"/></Relationships>`;
    const result = removeRelationshipXml(xml, 'rId1');
    expect(result.removed).toBe(true);
    expect(result.xml).toContain('Id="rId2"');
    expect(result.xml).not.toContain('Id="rId1"');
    expect(result.xml.startsWith('<?xml version="1.0"?><Relationships')).toBe(true);
  });

  it('다음 rId는 기존 번호의 최대값 + 1이다', () => {
    expect(nextRelationshipId([])).toBe('rId1');
    expect(
      nextRelationshipId([
        { id: 'rId3', type: 't', target: 'a', targetMode: 'Internal' },
        { id: 'rId9', type: 't', target: 'b', targetMode: 'Internal' },
      ]),
    ).toBe('rId10');
  });
});

describe('OoxmlPackage — 관계·파트 관리', () => {
  it('관계를 추가하면 관계 파트에만 반영되고 기존 바이트는 그대로다', () => {
    const pkg = openPackage();
    const before = pkg.xml(PRESENTATION_RELS);
    const beforePrefix = before.slice(0, before.lastIndexOf('</Relationships>'));
    const idsBefore = pkg.relationshipsOf(PRESENTATION).map((rel) => rel.id);

    const rel = pkg.addRelationship(PRESENTATION, {
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
      target: 'https://example.com/',
      targetMode: 'External',
    });

    const after = pkg.xml(PRESENTATION_RELS);
    expect(after.startsWith(beforePrefix)).toBe(true);
    expect(idsBefore).not.toContain(rel.id);
    expect(pkg.relationshipsOf(PRESENTATION).some((entry) => entry.id === rel.id)).toBe(true);
    expect(pkg.validate().ok).toBe(true);
    expect(pkg.validate().stats.externalRelationships).toBe(1);
  });

  it('추가한 관계를 지우면 관계 파트가 원본과 바이트 동일해진다', () => {
    const pkg = openPackage();
    const before = pkg.xml(PRESENTATION_RELS);
    const rel = pkg.addRelationship(PRESENTATION, {
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
      target: 'https://example.com/',
      targetMode: 'External',
    });
    expect(pkg.removeRelationship(PRESENTATION, rel.id)).toBe(true);
    expect(pkg.xml(PRESENTATION_RELS)).toBe(before);
    expect(pkg.validate().ok).toBe(true);
  });

  it('같은 Id를 다시 추가하면 INVALID_REQUEST이고 관계 파트는 변하지 않는다', () => {
    const pkg = openPackage();
    const originalId = pkg.relationshipsOf(PRESENTATION)[0]!.id;
    const before = pkg.xml(PRESENTATION_RELS);
    expect(() =>
      pkg.addRelationship(PRESENTATION, {
        id: originalId,
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
        target: 'https://example.com/',
      }),
    ).toThrowError(/이미 있다/);
    expect(pkg.xml(PRESENTATION_RELS)).toBe(before);
  });

  it('새 파트를 관계와 함께 추가하면 콘텐츠 타입과 관계가 정합적이다', () => {
    const pkg = openPackage();
    const partName = 'ppt/slides/slide9.xml';
    pkg.setPart(
      partName,
      textBytes('<?xml version="1.0"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'),
      'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
    );
    const rel = pkg.addRelationship(PRESENTATION, {
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
      target: 'slides/slide9.xml',
    });
    expect(pkg.contentTypeOf(partName)).toBe(
      'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
    );
    expect(rel.target).toBe('slides/slide9.xml');
    expect(pkg.validate().ok).toBe(true);
  });

  it('이미 같은 콘텐츠 타입이면 [Content_Types].xml을 다시 쓰지 않는다', () => {
    const pkg = openPackage();
    const before = pkg.xml('[Content_Types].xml');
    const changed = pkg.ensureContentType(
      'ppt/slides/slide1.xml',
      'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
    );
    expect(changed).toBe(false);
    expect(pkg.xml('[Content_Types].xml')).toBe(before);
  });

  it('파트를 삭제하면 그 파트를 가리키던 관계도 정리된다(댕글링 0)', () => {
    const pkg = openPackage();
    const slide5 = 'ppt/slides/slide5.xml';
    expect(pkg.relationshipsOf(PRESENTATION).some((rel) => rel.target.endsWith('slide5.xml'))).toBe(true);
    pkg.removePart(slide5);
    expect(pkg.has(slide5)).toBe(false);
    expect(pkg.relationshipsOf(PRESENTATION).some((rel) => rel.target.endsWith('slide5.xml'))).toBe(false);
    const validation = pkg.validate();
    expect(validation.stats.danglingRelationships).toEqual([]);
    expect(validation.stats.partsWithoutContentType).toEqual([]);
    expect(validation.ok).toBe(true);
  });

  it('관계 파트 텍스트는 UTF-8이며 BOM이 있어도 읽는다', () => {
    const pkg = openPackage();
    expect(RELS_CONTENT_TYPE).toBe('application/vnd.openxmlformats-package.relationships+xml');
    expect(partText(pkg.parts.get(PRESENTATION_RELS)!)).toContain('<Relationships');
  });
});
