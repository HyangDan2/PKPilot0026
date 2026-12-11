/**
 * A104 · A107 — PPTX Create / Import / Export / Reopen 무결성.
 *
 * 생성(pptxgenjs)과 편집(OPC 파트 치환)은 경로가 다르지만, 생성물도 이후에는 같은
 * 엔진이 맡는다. 여기서는 "만들고 → 열고 → 고치고 → 내보내고 → 다시 열기"의 전 구간에서
 * 리비전·구조 검증·바이트 동일성이 유지되는지 본다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { OoxmlPackage, unzipMap, buildManifest, diffManifests } from '@pkpilot0026/opc';
import { PptxDocument, revisionOfBytes } from '@pkpilot0026/pptx';
import { createPptx } from '../src/create/index';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);

describe('PPTX 생성 → 열기 → 편집 → 재열기', () => {
  it('표·발표자 노트가 있는 새 덱을 만들고 인벤토리로 확인한다', async () => {
    const bytes = await createPptx({
      title: 'WO-0001A 생성 검증',
      slides: [
        { title: '표지' },
        {
          title: '데이터',
          table: [
            ['항목', '값'],
            ['파트 보존', '100%'],
            ['미지원 유실', '0'],
          ],
          notes: '발표자 노트 본문',
        },
      ],
    });
    expect(bytes).toBeInstanceOf(Uint8Array);
    const doc = PptxDocument.open(bytes);
    expect(doc.slides()).toHaveLength(2);
    expect(doc.shapes(2).some((shape) => shape.table?.rows === 3)).toBe(true);
    expect(doc.slides()[1]!.notesPartName).toMatch(/notesSlide\d+\.xml$/);
    expect(doc.validate().ok).toBe(true);
    expect(doc.unsupportedFeatures().map((entry) => entry.feature)).toContain('notes.placeholder');
  });

  it('생성물 편집 → export → reopen에서 텍스트와 리비전이 일치한다', async () => {
    const bytes = await createPptx({
      slides: [
        { title: '표지' },
        {
          title: '데이터',
          table: [
            ['항목', '값'],
            ['파트 보존', '100%'],
          ],
        },
      ],
    });
    const doc = PptxDocument.open(bytes);
    const title = doc.findRuns('데이터')[0]!;
    const setResult = doc.setText({
      slideIndex: title.slideIndex,
      shapeId: title.shapeId,
      paragraphIndex: title.paragraphIndex,
      runIndex: title.runIndex,
      text: '데이터 (수정)',
    });
    expect(setResult.ok).toBe(true);
    if (!setResult.ok) return;

    const cell = doc.replaceText({ find: '100%', replace: '100% 보존' });
    expect(cell.ok).toBe(true);

    const out = await doc.export();
    expect(setResult.meta.revisionAfter).not.toBe(setResult.meta.revisionBefore);
    expect(revisionOfBytes(out).revision).toBe(doc.revision.revision);

    const reopened = PptxDocument.open(out);
    expect(reopened.findRuns('데이터 (수정)', { exact: false })).toHaveLength(1);
    expect(reopened.findRuns('100% 보존', { exact: false })).toHaveLength(1);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.identity.contentHash).toMatch(/^sha256:[0-9a-f]{64}$/);
    expect(await reopened.export()).toEqual(out);
  });

  it('변경 없는 문서는 export가 입력 바이트와 완전히 같다(원본 보존)', async () => {
    const doc = PptxDocument.open(INPUT);
    const out = await doc.export();
    expect(out.length).toBe(INPUT.length);
    expect(Array.from(out)).toEqual(Array.from(INPUT));
    expect(revisionOfBytes(out).revision).toBe(doc.revision.revision);

    const created = await createPptx({ slides: [{ title: '한 장' }] });
    const createdDoc = PptxDocument.open(created);
    expect(Array.from(await createdDoc.export())).toEqual(Array.from(created));
  });

  it('편집 후 export는 결정론적이며 재열기→재내보내기가 같은 바이트를 낸다', async () => {
    const doc = PptxDocument.open(INPUT);
    doc.replaceText({ find: 'REPLACE_ME_RUN', replace: 'GATE_A1_OK' });
    const first = await doc.export();
    const second = await doc.export();
    expect(Array.from(first)).toEqual(Array.from(second));
    const reopened = PptxDocument.open(first);
    expect(Array.from(await reopened.export())).toEqual(Array.from(first));
  });

  it('편집 문서는 비대상 파트 60개가 바이트 동일하다(미대상 객체 유실 0건)', async () => {
    const doc = PptxDocument.open(INPUT);
    doc.replaceText({ find: 'REPLACE_ME_RUN', replace: 'GATE_A1_OK' });
    const out = await doc.export();
    const diff = diffManifests(buildManifest(unzipMap(INPUT)), buildManifest(unzipMap(out)));
    expect(diff.changed).toEqual(['ppt/slides/slide3.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
    expect(diff.unchanged).toHaveLength(60);
    expect(OoxmlPackage.open(out, { validate: true }).detectFormat()).toBe('pptx');
  });
});
