/**
 * A004 — 기존 PPTX 가져오기 → 대상 런 편집 → 내보내기, 보존 증명.
 *
 * 픽스처(`fixtures/pptx/complex-deck.pptx`)는 61파트 5슬라이드 덱이다: 도형, 표(5×3),
 * 차트 + 임베디드 워크북, PNG 2 + 썸네일, 노트 슬라이드 5 + 노트마스터, customXml 3파트,
 * 테마/마스터/레이아웃 11파트. 어느 JS 생성 라이브러리도 이걸 재생성할 수 없다.
 *
 * 그래서 검증은 "생성물이 비슷한가"가 아니라 **"건드리지 않은 파트가 바이트 그대로인가"**다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

const FIXTURE = new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url);
const INPUT = new Uint8Array(readFileSync(fileURLToPath(FIXTURE)));

function openDoc(): PptxDocument {
  return PptxDocument.open(INPUT);
}

function partTextOf(bytes: Uint8Array, partName: string): string {
  const data = unzipMap(bytes).get(partName);
  if (!data) throw new Error(`${partName} 없음`);
  return new TextDecoder().decode(data);
}

describe('PPTX 보존 편집 — 기준선 확인', () => {
  it('슬라이드 순서는 p:sldIdLst + 관계에서 나오고, 노트 파트도 관계로 해석한다', () => {
    const doc = openDoc();
    const slides = doc.slides();
    expect(slides.map((slide) => slide.partName)).toEqual([
      'ppt/slides/slide1.xml',
      'ppt/slides/slide2.xml',
      'ppt/slides/slide3.xml',
      'ppt/slides/slide4.xml',
      'ppt/slides/slide5.xml',
    ]);
    // 노트 파트 번호는 슬라이드 번호와 일치하지 않는다(파일명 추측 금지의 근거).
    const notes = slides[2]!.notesPartName;
    expect(notes).toMatch(/^ppt\/notesSlides\/notesSlide\d+\.xml$/);

    const validation = doc.validate();
    expect(validation.ok).toBe(true);
    expect(validation.stats.parts).toBe(61);
    expect(validation.stats.danglingRelationships).toEqual([]);
    expect(validation.stats.partsWithoutContentType).toEqual([]);
  });

  it('문서 정체성은 호출자가 발급하고 엔진은 콘텐츠 해시로 검증한다', () => {
    const doc = openDoc();
    expect(doc.identity.documentType).toBe('pptx');
    expect(doc.identity.contentHash).toMatch(/^sha256:[0-9a-f]{64}$/);
    expect(doc.identity.byteLength).toBe(INPUT.length);
    expect(doc.revision.revision).toMatch(/^sha256:[0-9a-f]{12}:\d+$/);
    expect(doc.context().parts).toBeDefined();
    expect(doc.context().format).toBe('pptx');
  });
});

describe('PPTX 보존 편집 — 대상 런만 바뀐다', () => {
  it('런 하나를 편집하면 60/61 파트가 바이트 동일하고 재열기에서 확인된다', async () => {
    const doc = openDoc();
    const target = doc.findRuns('REPLACE_ME_RUN');
    expect(target).toHaveLength(1);

    const result = doc.setText({
      slideIndex: target[0]!.slideIndex,
      shapeId: target[0]!.shapeId,
      paragraphIndex: target[0]!.paragraphIndex,
      runIndex: target[0]!.runIndex,
      text: 'WO-0000A 검증 완료 & 100% <보존>',
      expectedText: 'REPLACE_ME_RUN',
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual(['ppt/slides/slide3.xml']);
    expect(result.meta.revisionAfter).not.toBe(result.meta.revisionBefore);
    expect(result.meta.unsupported.map((entry) => entry.feature)).toContain('chart.part');

    const out = await doc.export();
    const diff = diffManifests(buildManifest(unzipMap(INPUT)), buildManifest(unzipMap(out)));
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
    expect(diff.changed).toEqual(['ppt/slides/slide3.xml']);
    expect(diff.unchanged).toHaveLength(60);

    const reopened = PptxDocument.open(out);
    expect(reopened.slides()).toHaveLength(5);
    expect(reopened.findRuns('WO-0000A 검증 완료 & 100% <보존>').map((run) => run.slideIndex)).toEqual([3]);
  });

  it('변경 구간은 대상 런 내부에 머문다(파트 전체 재작성 없음)', () => {
    const doc = openDoc();
    const target = doc.findRuns('REPLACE_ME_RUN')[0]!;
    doc.setText({
      slideIndex: target.slideIndex,
      shapeId: target.shapeId,
      paragraphIndex: target.paragraphIndex,
      runIndex: target.runIndex,
      text: '구간 검증',
    });
    const beforeXml = partTextOf(INPUT, 'ppt/slides/slide3.xml');
    const afterXml = partTextOf(doc.save(), 'ppt/slides/slide3.xml');

    const original = beforeXml.indexOf('REPLACE_ME_RUN');
    const edited = afterXml.indexOf('구간 검증');
    expect(original).toBeGreaterThan(0);
    expect(edited).toBeGreaterThan(0);
    // 앞부분(런 시작 전까지)과 뒷부분은 문자 단위로 동일하다.
    const prefix = beforeXml.slice(0, original);
    expect(afterXml.startsWith(prefix)).toBe(true);
    const suffix = beforeXml.slice(original + 'REPLACE_ME_RUN'.length);
    expect(afterXml.endsWith(suffix)).toBe(true);
  });

  it('표 셀 런을 편집해도 표 구조와 형제 셀이 남는다', () => {
    const doc = openDoc();
    const cellRun = doc.allRuns().find((run) => run.text === 'byte-identical unless targeted');
    expect(cellRun?.cell).toBeTruthy();
    const result = doc.setText({
      slideIndex: cellRun!.slideIndex,
      shapeId: cellRun!.shapeId,
      paragraphIndex: cellRun!.paragraphIndex,
      runIndex: cellRun!.runIndex,
      text: 'byte-identical (검증됨)',
    });
    expect(result.ok).toBe(true);
    const diff = diffManifests(buildManifest(unzipMap(INPUT)), buildManifest(unzipMap(doc.save())));
    expect(diff.changed).toEqual(['ppt/slides/slide2.xml']);
    expect(doc.allRuns().filter((run) => run.cell !== null)).toHaveLength(15);
  });

  it('앞뒤 공백은 xml:space="preserve"로만 보존한다', () => {
    const doc = openDoc();
    const target = doc.findRuns('REPLACE_ME_RUN')[0]!;
    doc.setText({
      slideIndex: target.slideIndex,
      shapeId: target.shapeId,
      paragraphIndex: target.paragraphIndex,
      runIndex: target.runIndex,
      text: '  앞뒤 공백 유지  ',
    });
    const part = partTextOf(doc.save(), 'ppt/slides/slide3.xml');
    expect(part).toContain('xml:space="preserve"');
    expect(PptxDocument.open(doc.save()).findRuns('앞뒤 공백 유지', { exact: false })).toHaveLength(1);
  });
});

describe('PPTX 보존 편집 — 배치·멱등·무변경 내보내기', () => {
  it('배치는 지목한 파트만 바꾼다', () => {
    const doc = openDoc();
    const title = doc.allRuns().find((run) => run.text === 'Office Standalone')!;
    const caption = doc.allRuns().find((run) => run.text === 'Untouched shape with its own style')!;
    const result = doc.setTexts({
      operations: [
        {
          slideIndex: title.slideIndex,
          shapeId: title.shapeId,
          paragraphIndex: title.paragraphIndex,
          runIndex: title.runIndex,
          text: 'Office Standalone 1.0',
        },
        {
          slideIndex: caption.slideIndex,
          shapeId: caption.shapeId,
          paragraphIndex: caption.paragraphIndex,
          runIndex: caption.runIndex,
          text: 'still its own style',
        },
      ],
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect([...result.value.partsChanged].sort()).toEqual(['ppt/slides/slide1.xml', 'ppt/slides/slide5.xml']);
    const diff = diffManifests(buildManifest(unzipMap(INPUT)), buildManifest(unzipMap(doc.save())));
    expect(diff.changed.sort()).toEqual(['ppt/slides/slide1.xml', 'ppt/slides/slide5.xml']);
  });

  it('같은 값을 두 번 쓰면 파트가 다시 쓰이지 않고 리비전도 그대로다', () => {
    const doc = openDoc();
    const target = doc.findRuns('REPLACE_ME_RUN')[0]!;
    const request = {
      slideIndex: target.slideIndex,
      shapeId: target.shapeId,
      paragraphIndex: target.paragraphIndex,
      runIndex: target.runIndex,
      text: '같은 값',
    };
    expect(doc.setText(request).ok).toBe(true);
    const afterFirst = doc.save();
    const second = doc.setText(request);
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    expect(second.meta.changedParts).toEqual([]);
    expect(second.meta.revisionAfter).toBe(second.meta.revisionBefore);
    expect(Array.from(doc.save())).toEqual(Array.from(afterFirst));
  });

  it('변경이 없으면 export()는 원본 바이트를 그대로 돌려준다(No-op 보존)', async () => {
    const doc = openDoc();
    const out = await doc.export();
    expect(out.length).toBe(INPUT.length);
    expect(Array.from(out)).toEqual(Array.from(INPUT));
    expect(buildManifest(unzipMap(out))).toEqual(buildManifest(unzipMap(INPUT)));
  });
});

describe('PPTX 보존 편집 — 오류 계약은 무변경이다', () => {
  it('없는 대상·모호한 대상·오래된 리비전·표현 불가 값은 파트를 건드리지 않는다', () => {
    const doc = openDoc();
    const baseline = buildManifest(unzipMap(INPUT));

    const notFound = doc.setText({ slideIndex: 3, shapeId: '4', paragraphIndex: 9, runIndex: 0, text: 'x' });
    expect(notFound.ok).toBe(false);
    if (!notFound.ok) {
      expect(notFound.error.code).toBe('TARGET_NOT_FOUND');
      expect(notFound.error.recoverable).toBe(true);
    }

    const ambiguous = doc.setText({ slideIndex: 3, paragraphIndex: 0, runIndex: 0, text: 'x' });
    expect(ambiguous.ok).toBe(false);
    if (!ambiguous.ok) expect(ambiguous.error.code).toBe('AMBIGUOUS_TARGET');

    const target = doc.findRuns('REPLACE_ME_RUN')[0]!;
    const stale = doc.setText({
      slideIndex: target.slideIndex,
      shapeId: target.shapeId,
      paragraphIndex: target.paragraphIndex,
      runIndex: target.runIndex,
      text: 'x',
      expectedText: '다른 값',
    });
    expect(stale.ok).toBe(false);
    if (!stale.ok) expect(stale.error.code).toBe('STALE_REVISION');

    const control = doc.setText({
      slideIndex: target.slideIndex,
      shapeId: target.shapeId,
      paragraphIndex: target.paragraphIndex,
      runIndex: target.runIndex,
      text: 'bell\u0007char',
    });
    expect(control.ok).toBe(false);
    if (!control.ok) expect(control.error.code).toBe('UNSUPPORTED_VALUE');

    const invalid = doc.setText({ slideIndex: 0, paragraphIndex: 0, runIndex: 0, text: 'x' } as never);
    expect(invalid.ok).toBe(false);
    if (!invalid.ok) expect(invalid.error.code).toBe('INVALID_REQUEST');

    const diff = diffManifests(baseline, buildManifest(unzipMap(doc.save())));
    expect(diff).toMatchObject({ added: [], removed: [], changed: [], identicalPayload: true });
  });

  it('중간에 실패한 배치는 부분 편집을 남기지 않는다', () => {
    const doc = openDoc();
    const title = doc.allRuns().find((run) => run.text === 'Office Standalone')!;
    const result = doc.setTexts({
      operations: [
        {
          slideIndex: 1,
          shapeId: title.shapeId,
          paragraphIndex: 0,
          runIndex: 0,
          text: '바뀌면 안 됨',
        },
        { slideIndex: 3, shapeId: 'nope', paragraphIndex: 99, runIndex: 0, text: '실패' },
      ],
    });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('BATCH_CONFLICT');
    const diff = diffManifests(buildManifest(unzipMap(INPUT)), buildManifest(unzipMap(doc.save())));
    expect(diff).toMatchObject({ added: [], removed: [], changed: [], identicalPayload: true });
  });
});

describe('PPTX 보존 편집 — 인벤토리', () => {
  it('inspect()가 문서·객체·미지원 기능을 한 번에 보고한다', () => {
    const doc = openDoc();
    const inventory = doc.inspect();
    expect(inventory.format).toBe('pptx');
    expect(inventory.parts).toHaveLength(61);
    expect(inventory.objects.filter((entry) => entry.object.kind === 'slide')).toHaveLength(5);
    const runObjects = inventory.objects.filter((entry) => entry.object.kind === 'run');
    expect(runObjects.length).toBeGreaterThan(20);
    expect(runObjects.every((entry) => entry.object.partName.startsWith('ppt/slides/'))).toBe(true);
    const features = inventory.unsupported.map((entry) => entry.feature);
    expect(features).toEqual(
      expect.arrayContaining(['chart.part', 'embedded.object', 'notes.placeholder', 'customXml.item']),
    );
    expect(inventory.unsupported.every((entry) => entry.action === 'preserved')).toBe(true);
    expect(inventory.validation.ok).toBe(true);
  });
});
