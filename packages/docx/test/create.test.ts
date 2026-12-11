/**
 * DOCX 생성 경로 — `docx@9.16.2` (생성 전용).
 *
 * 생성 라사브러리는 자기 모델 밖의 객체를 표현할 수 없으므로 가져온 문서 편집에는 쓰지 않는다.
 * 여기서는 "새 문서 생성 → 같은 엔진으로 편집"이 이어지는지만 증명한다.
 */
import { describe, expect, it } from 'vitest';

import { OoxmlPackage } from '@pkpilot0026/opc';
import { DocxDocument } from '@pkpilot0026/docx';

import { createDocx } from '../src/create/index';

describe('DOCX 생성 경로', () => {
  it('새 문서를 만들고 같은 엔진으로 편집·재내보내기한다', async () => {
    const bytes = await createDocx({
      title: 'WO-0000A 생성 검증',
      paragraphs: [{ text: '제목', heading: true }, { text: '본문 첫 문단' }, { text: '본문 둘째 문단' }],
    });
    expect(bytes).toBeInstanceOf(Uint8Array);

    const created = DocxDocument.open(bytes);
    expect(created.bodyPartName).toBe('word/document.xml');
    expect(created.validate().ok).toBe(true);
    expect(created.findRuns('본문 첫 문단')).toHaveLength(1);

    const target = created.findRuns('본문 첫 문단')[0]!;
    const edited = created.setText({
      kind: 'paragraph',
      paragraphIndex: target.paragraphIndex,
      runIndex: target.runIndex,
      text: '본문 첫 문단 (수정)',
    });
    expect(edited.ok).toBe(true);

    const out = await created.export();
    expect(DocxDocument.open(out).findRuns('본문 첫 문단 (수정)')).toHaveLength(1);
    expect(OoxmlPackage.open(out).detectFormat()).toBe('docx');
  });

  it('생성물의 구조가 정합적이다', async () => {
    const bytes = await createDocx({ paragraphs: [{ text: '한 문단' }] });
    const pkg = OoxmlPackage.open(bytes, { validate: true });
    expect(pkg.validate().stats.danglingRelationships).toEqual([]);
    expect(pkg.validate().stats.partsWithoutContentType).toEqual([]);
  });
});
