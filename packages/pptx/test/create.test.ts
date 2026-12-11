/**
 * PPTX 생성 경로 — `pptxgenjs@4.0.1` (생성 전용, 편집에는 쓰지 않는다).
 *
 * 생성과 편집을 분리해 평가한다는 WO-0000A Mandatory Evaluation의 실행 증거다:
 * 생성은 "새 문서", 편집은 "OPC 파트 치환"으로 경로가 다르고, 생성물도 이후 편집은
 * 같은 엔진(`PptxDocument`)이 맡는다.
 */
import { describe, expect, it } from 'vitest';

import { OoxmlPackage, unzipMap } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

import { createPptx } from '../src/create/index';

describe('PPTX 생성 경로', () => {
  it('새 덱을 만들고, 같은 엔진으로 열어 편집·재내보내기까지 이어진다', async () => {
    const bytes = await createPptx({
      title: 'WO-0000A 생성 검증',
      slides: [
        { title: '표지', bullets: [] },
        { title: '내용', bullets: ['첫 항목', '둘째 항목'] },
      ],
    });

    expect(bytes).toBeInstanceOf(Uint8Array);
    expect(bytes.length).toBeGreaterThan(1000);
    expect(unzipMap(bytes).has('ppt/presentation.xml')).toBe(true);

    const created = PptxDocument.open(bytes);
    expect(created.slides()).toHaveLength(2);
    expect(created.validate().ok).toBe(true);
    const texts = created.allRuns().map((run) => run.text);
    expect(texts.join(' ')).toContain('표지');
    expect(texts.join(' ')).toContain('첫 항목');

    const title = created.findRuns('내용')[0]!;
    const edited = created.setText({
      slideIndex: title.slideIndex,
      shapeId: title.shapeId,
      paragraphIndex: title.paragraphIndex,
      runIndex: title.runIndex,
      text: '내용 (수정)',
    });
    expect(edited.ok).toBe(true);
    expect(edited.ok && edited.meta.changedParts).toEqual([`ppt/slides/slide2.xml`]);

    const out = await created.export();
    const reopened = PptxDocument.open(out);
    expect(reopened.findRuns('내용 (수정)')).toHaveLength(1);
    expect(OoxmlPackage.open(out).detectFormat()).toBe('pptx');
  });

  it('생성물은 파트·관계·콘텐츠 타입이 정합적이다(구조 검증 통과)', async () => {
    const bytes = await createPptx({ slides: [{ title: '한 장' }] });
    const pkg = OoxmlPackage.open(bytes, { validate: true });
    const validation = pkg.validate();
    expect(validation.ok).toBe(true);
    expect(validation.stats.danglingRelationships).toEqual([]);
    expect(validation.stats.externalRelationships).toBe(0);
  });
});
