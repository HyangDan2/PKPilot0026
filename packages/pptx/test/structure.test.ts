/**
 * WO-0002A A204 — PPTX 슬라이드 구조 제어 (추가·복제·삭제·순서).
 *
 * 검증 기준은 "슬라이드가 하나 늘었나"가 아니라 **패키지가 정합적인가**다:
 * `p:sldIdLst` 항목 · `presentation.xml.rels` 관계 · 슬라이드/노트 파트 ·
 * `[Content_Types].xml` Override가 한 묶음으로 맞고, 건드리지 않은 파트는 바이트 그대로다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import {
  buildManifest,
  diffManifests,
  readRelationships,
  resolveTarget,
  unzipMap,
} from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const BASE = buildManifest(unzipMap(INPUT));

function opened(): PptxDocument {
  return PptxDocument.open(INPUT);
}

function diffOf(bytes: Uint8Array) {
  return diffManifests(BASE, buildManifest(unzipMap(bytes)));
}

function slideIdListOf(bytes: Uint8Array) {
  const xml = new TextDecoder().decode(unzipMap(bytes).get('ppt/presentation.xml'));
  return [...xml.matchAll(/<p:sldId\b[^>]*>/g)].map((match) => ({
    id: Number(/\bid="(\d+)"/.exec(match[0])?.[1]),
    relId: /\br:id="([^"]+)"/.exec(match[0])?.[1] ?? '',
  }));
}

describe('A204 — 슬라이드 추가', () => {
  it('레이아웃 관계·콘텐츠 타입·sldIdLst 항목을 함께 만들고, 다른 슬라이드는 그대로 둔다', () => {
    const doc = opened();
    const result = doc.addSlide({ title: 'WO-0002A 신규' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.slideIndex).toBe(6);
    expect(result.value.partName).toBe('ppt/slides/slide6.xml');
    expect(result.value.layoutPartName).toMatch(/^ppt\/slideLayouts\/slideLayout\d+\.xml$/);
    expect(result.value.notesPartName).toBeNull();
    expect(result.meta.changedParts).toEqual(
      expect.arrayContaining(['ppt/slides/slide6.xml', 'ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels']),
    );

    const out = doc.save();
    const parts = unzipMap(out);
    expect(parts.has('ppt/slides/slide6.xml')).toBe(true);
    expect(parts.has('ppt/slides/_rels/slide6.xml.rels')).toBe(true);
    expect(new TextDecoder().decode(parts.get('[Content_Types].xml'))).toContain('/ppt/slides/slide6.xml');

    // 새 슬라이드는 실제 레이아웃 파트를 가리킨다(파일명 추측 없음).
    const rels = readRelationships(parts, 'ppt/slides/_rels/slide6.xml.rels');
    const layout = rels.find((rel) => rel.type.endsWith('/slideLayout'));
    expect(layout).toBeDefined();
    expect(parts.has(resolveTarget('ppt/slides/slide6.xml', layout!)!)).toBe(true);

    // 파일명 순서와 sldIdLst 순서가 일치한다(끝에 추가).
    const ids = slideIdListOf(out);
    expect(ids).toHaveLength(6);
    expect(ids[5]!.id).toBe(261);
    expect(ids.map((entry) => entry.relId)).toContain('rId13');

    const reopened = PptxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.validate().stats.danglingRelationships).toEqual([]);
    expect(reopened.slides()).toHaveLength(6);
    expect(reopened.findRuns('WO-0002A 신규')).toHaveLength(1);

    // 기존 5개 슬라이드 파트는 바이트 그대로다.
    const diff = diffOf(out);
    expect(diff.added.sort()).toEqual(['ppt/slides/_rels/slide6.xml.rels', 'ppt/slides/slide6.xml']);
    expect(diff.removed).toEqual([]);
    expect(diff.changed).not.toContain('ppt/slides/slide1.xml');
    expect(diff.changed).not.toContain('ppt/slides/slide5.xml');
  });

  it('원하는 위치에 넣고 레이아웃을 고를 수 있다', () => {
    const doc = opened();
    const layouts = doc.addSlide({ position: 2, layoutIndex: 3 });
    expect(layouts.ok).toBe(true);
    if (!layouts.ok) return;
    expect(layouts.value.slideIndex).toBe(2);
    expect(layouts.value.layoutPartName).toBe('ppt/slideLayouts/slideLayout3.xml');
    const out = doc.save();
    expect(slideIdListOf(out).map((entry) => entry.id)[1]).toBe(261);
    expect(PptxDocument.open(out).slides()[1]!.partName).toBe(layouts.value.partName);
  });

  it('없는 레이아웃은 TARGET_NOT_FOUND이고 패키지를 바꾸지 않는다', () => {
    const doc = opened();
    const result = doc.addSlide({ layoutPartName: 'ppt/slideLayouts/slideLayout99.xml' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('TARGET_NOT_FOUND');
    expect(diffOf(doc.save()).identicalPayload).toBe(true);
  });

  it('범위를 벗어난 위치는 INVALID_REQUEST다', () => {
    const doc = opened();
    const result = doc.addSlide({ position: 99 });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('INVALID_REQUEST');
    expect(diffOf(doc.save()).identicalPayload).toBe(true);
  });
});

describe('A204 — 슬라이드 복제', () => {
  it('노트가 있는 슬라이드를 복제하면 노트 파트도 새로 만들고 원본은 그대로 둔다', () => {
    const doc = opened();
    const source = doc.slides()[2]!;
    expect(source.notesPartName).not.toBeNull();
    const result = doc.duplicateSlide({ slideIndex: 3 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.slideIndex).toBe(4);
    expect(result.value.notesPartName).not.toBe(source.notesPartName);

    const out = doc.save();
    const reopened = PptxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.slides()).toHaveLength(6);
    const copy = reopened.slides()[3]!;
    expect(copy.partName).not.toBe(source.partName);
    expect(copy.notesPartName).toBe(result.value.notesPartName);
    const notesXml = new TextDecoder().decode(unzipMap(out).get(copy.notesPartName!));
    expect(notesXml).toContain('발표자 노트');

    // 슬라이드 텍스트·도형 수가 원본과 같다.
    expect(reopened.shapes(4).length).toBe(reopened.shapes(3).length);
    expect(reopened.runs(4).map((run) => run.text)).toEqual(reopened.runs(3).map((run) => run.text));

    // 원본 슬라이드 파트는 바이트 그대로.
    const diff = diffOf(out);
    expect(diff.changed).not.toContain(source.partName);
    expect(diff.added).toHaveLength(4); // slide + rels + notes + notes rels
    expect(diff.removed).toEqual([]);
  });

  it('미디어는 복제하지 않고 관계로 공유한다(이미지 유실·중복 0)', () => {
    const doc = opened();
    const result = doc.duplicateSlide({ slideIndex: 5, position: 6 });
    expect(result.ok).toBe(true);
    const out = doc.save();
    const parts = unzipMap(out);
    const media = [...parts.keys()].filter((name) => name.startsWith('ppt/media/'));
    expect(media.sort()).toEqual(['ppt/media/image1.png', 'ppt/media/image2.png']);
    const copyRels = readRelationships(parts, 'ppt/slides/_rels/slide6.xml.rels');
    expect(
      copyRels
        .filter((rel) => rel.type.endsWith('/image'))
        .map((rel) => resolveTarget('ppt/slides/slide6.xml', rel)),
    ).toEqual(['ppt/media/image1.png', 'ppt/media/image2.png']);
    expect(PptxDocument.open(out).validate().ok).toBe(true);
  });

  it('없는 슬라이드 복제는 TARGET_NOT_FOUND다', () => {
    const doc = opened();
    const result = doc.duplicateSlide({ slideIndex: 9 });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('TARGET_NOT_FOUND');
    expect(diffOf(doc.save()).identicalPayload).toBe(true);
  });
});

describe('A204 — 슬라이드 삭제·순서', () => {
  it('노트가 있는 슬라이드를 지우면 노트·관계·콘텐츠 타입이 함께 정리된다', () => {
    const doc = opened();
    const slide = doc.slides()[2]!;
    const notes = slide.notesPartName!;
    const result = doc.deleteSlide({ slideIndex: 3 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.removedParts).toEqual(expect.arrayContaining([slide.partName, notes]));
    expect(result.value.slidesRemaining).toBe(4);

    const out = doc.save();
    const parts = unzipMap(out);
    expect(parts.has(slide.partName)).toBe(false);
    expect(parts.has(notes)).toBe(false);
    const contentTypes = new TextDecoder().decode(parts.get('[Content_Types].xml'));
    expect(contentTypes).not.toContain(`/${slide.partName}`);
    expect(contentTypes).not.toContain(`/${notes}`);
    expect(slideIdListOf(out)).toHaveLength(4);

    const reopened = PptxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.validate().stats.danglingRelationships).toEqual([]);
    expect(reopened.slides()).toHaveLength(4);

    // 지우지 않은 슬라이드는 한 바이트도 바뀌지 않는다.
    const diff = diffOf(out);
    expect(diff.removed.sort()).toEqual(
      [notes, 'ppt/notesSlides/_rels/notesSlide2.xml.rels', slide.partName, 'ppt/slides/_rels/slide3.xml.rels'].sort(),
    );
    const changedSlides = diff.changed.filter((name) => name.startsWith('ppt/slides/slide'));
    expect(changedSlides).toEqual([]);
  });

  it('미디어가 걸린 슬라이드를 지워도 미디어 파트는 보존한다', () => {
    const doc = opened();
    const result = doc.deleteSlide({ slideIndex: 5 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.retainedMedia).toEqual(expect.arrayContaining(['ppt/media/image1.png', 'ppt/media/image2.png']));
    const parts = unzipMap(doc.save());
    expect(parts.has('ppt/media/image1.png')).toBe(true);
    expect(parts.has('ppt/media/image2.png')).toBe(true);
    expect(PptxDocument.open(doc.save()).validate().ok).toBe(true);
  });

  it('마지막 슬라이드는 삭제하지 않는다(문서 무변경)', () => {
    const doc = opened();
    for (let remaining = 5; remaining > 1; remaining -= 1) {
      expect(doc.deleteSlide({ slideIndex: 1 }).ok).toBe(true);
    }
    const last = doc.deleteSlide({ slideIndex: 1 });
    expect(last.ok).toBe(false);
    if (!last.ok) expect(last.error.code).toBe('INVALID_REQUEST');
    expect(doc.slides()).toHaveLength(1);
  });

  it('순서 변경은 p:sldIdLst만 건드리고 sldId 값은 보존한다', () => {
    const doc = opened();
    const before = doc.slides().map((slide) => slide.partName);
    const result = doc.moveSlide({ slideIndex: 5, toIndex: 1 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const out = doc.save();
    const after = PptxDocument.open(out).slides().map((slide) => slide.partName);
    expect(after[0]).toBe(before[4]);
    expect(after.slice(1)).toEqual(before.slice(0, 4));

    const ids = slideIdListOf(out);
    expect(ids.map((entry) => entry.id).sort()).toEqual([256, 257, 258, 259, 260]);
    expect(ids[0]!.id).toBe(260);

    const diff = diffOf(out);
    expect(diff.changed).toEqual(['ppt/presentation.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
  });

  it('범위를 벗어난 이동은 INVALID_REQUEST다', () => {
    const doc = opened();
    expect(doc.moveSlide({ slideIndex: 2, toIndex: 0 }).ok).toBe(false);
    expect(doc.moveSlide({ slideIndex: 2, toIndex: 9 }).ok).toBe(false);
    expect(diffOf(doc.save()).identicalPayload).toBe(true);
  });
});
