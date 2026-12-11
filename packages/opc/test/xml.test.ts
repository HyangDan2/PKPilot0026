/**
 * XML 계층 — 외과적 텍스트 치환의 단위 검증.
 *
 * 이 파일이 지키는 계약: "쓰기는 주소 지정한 런의 내부 구간만 바꾼다".
 * 파서→직렬화 방식이면 통과할 수 없는 검사들이다(속성 순서·빈 요소 표기·공백 보존).
 */
import { describe, expect, it } from 'vitest';

import {
  applyTextEdits,
  decodeEntities,
  diffRange,
  elementHistogram,
  escapeXmlText,
  iterTags,
  replaceRunText,
  scanDocxRuns,
  scanPptxRuns,
  xmlValidation,
} from '@pkpilot0026/opc';

const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/></p:nvSpPr><p:txBody><a:p><a:r><a:rPr lang="ko-KR"/><a:t>Hello</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`;

describe('XML 스캔·치환', () => {
  it('태그를 순회하며 주석·CDATA·PI를 건너뛴다', () => {
    const xml = `<?xml version="1.0"?><!-- c --><a:root><![CDATA[<not-a-tag>]]><a:t>x</a:t></a:root>`;
    const names = [...iterTags(xml)].map((tag) => tag.name);
    expect(names).toEqual(['a:root', 'a:t', 'a:t', 'a:root']);
  });

  it('PPTX 런을 도형·문단·런 주소와 함께 스캔한다', () => {
    const runs = scanPptxRuns(SLIDE, 'ppt/slides/slide1.xml');
    expect(runs).toHaveLength(1);
    expect(runs[0]).toMatchObject({
      text: 'Hello',
      shapeId: '2',
      shapeName: 'Title 1',
      paragraphIndex: 0,
      runIndex: 0,
      partName: 'ppt/slides/slide1.xml',
    });
  });

  it('치환은 런 내부 한 구간만 바꾸고 나머지 바이트를 보존한다', () => {
    const run = scanPptxRuns(SLIDE, 'ppt/slides/slide1.xml')[0]!;
    const result = replaceRunText(SLIDE, run, '안녕 & <세계>');
    expect(result.changedRange).not.toBeNull();
    const range = result.changedRange!;
    expect(range.start).toBeGreaterThanOrEqual(run.innerStart);
    expect(range.endA).toBeLessThanOrEqual(run.innerEnd);
    expect(result.xml.slice(0, run.innerStart)).toBe(SLIDE.slice(0, run.innerStart));
    expect(result.xml.slice(range.endB)).toBe(SLIDE.slice(range.endA));
    expect(result.xml).toContain('안녕 &amp; &lt;세계&gt;');
    expect(xmlValidation(result.xml).ok).toBe(true);
    expect(elementHistogram(result.xml)).toEqual(elementHistogram(SLIDE));
  });

  it('공백이 필요할 때만 xml:space="preserve"를 추가한다', () => {
    const run = scanPptxRuns(SLIDE, 'ppt/slides/slide1.xml')[0]!;
    const trimmed = replaceRunText(SLIDE, run, '공백없음');
    expect(trimmed.xml).not.toContain('xml:space');
    const spaced = replaceRunText(SLIDE, run, ' 앞 공백');
    expect(spaced.xml).toContain('xml:space="preserve"');
  });

  it('같은 값은 변경 구간이 없다(멱등)', () => {
    const run = scanPptxRuns(SLIDE, 'ppt/slides/slide1.xml')[0]!;
    const result = replaceRunText(SLIDE, run, 'Hello');
    expect(result.changedRange).toBeNull();
    expect(result.xml).toBe(SLIDE);
  });

  it('겹치는 편집은 BATCH_CONFLICT로 거부한다', () => {
    const runs = scanDocxRuns('<w:body><w:p><w:r><w:t>a</w:t></w:r></w:p></w:body>', 'word/document.xml');
    expect(runs).toHaveLength(1);
    expect(() => applyTextEdits('<w:body/>', [
      { run: runs[0]!, text: 'x' },
      { run: runs[0]!, text: 'y' },
    ])).toThrow(/겹치는/);
  });

  it('XML 1.0이 표현할 수 없는 문자는 UNSUPPORTED_VALUE', () => {
    const run = scanPptxRuns(SLIDE, 'ppt/slides/slide1.xml')[0]!;
    expect(() => replaceRunText(SLIDE, run, 'a\u0000b')).toThrow(/XML 1.0/);
  });

  it('엔티티 해석·이스케이프가 왕복한다', () => {
    expect(decodeEntities('&lt;a&gt;&amp;&quot;&apos;&#65;&#x42;')).toBe('<a>&"\'AB');
    expect(escapeXmlText('<a> & b')).toBe('&lt;a&gt; &amp; b');
  });

  it('diffRange는 단일 연속 구간을 돌려준다', () => {
    expect(diffRange('abcdef', 'abcXef')).toEqual({ start: 3, endA: 4, endB: 4 });
    expect(diffRange('same', 'same')).toBeNull();
  });
});
