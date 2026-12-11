/**
 * A106 — 텍스트 읽기/찾기/치환.
 *
 * 치환은 대상 런의 내부 구간만 바꾼다. 비대상 파트는 바이트 그대로이고, 런의 `a:rPr`
 * (글꼴·크기·색·굵기)도 그대로 남는다. 여러 런에 걸친 매치는 서식을 보존할 수 없으므로
 * 건너뛰고 구조적으로 보고한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildManifest, diffManifests, unzipMap, partText } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const BASELINE = buildManifest(unzipMap(INPUT));

function openDoc(): PptxDocument {
  return PptxDocument.open(INPUT);
}

function changedParts(bytes: Uint8Array): string[] {
  return diffManifests(BASELINE, buildManifest(unzipMap(bytes))).changed;
}

describe('PPTX 텍스트 찾기', () => {
  it('부분 일치·오프셋·주소를 준다', () => {
    const doc = openDoc();
    const result = doc.findText({ text: 'Sprint' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.total).toBe(1);
    expect(result.value.matches[0]).toMatchObject({
      slideIndex: 3,
      partName: 'ppt/slides/slide3.xml',
      shapeId: '3',
      paragraphIndex: 0,
      runIndex: 0,
      offset: 0,
    });
    expect(result.meta.changedParts).toEqual([]);
  });

  it('대소문자 구분이 기본이고 끌 수 있다', () => {
    const doc = openDoc();
    const sensitive = doc.findText({ text: 'sprint' });
    expect(sensitive.ok && sensitive.value.total).toBe(0);
    const insensitive = doc.findText({ text: 'sprint', caseSensitive: false });
    expect(insensitive.ok && insensitive.value.total).toBe(1);
  });

  it('exact는 런 전체 텍스트가 같을 때만 찾는다', () => {
    const doc = openDoc();
    const partial = doc.findText({ text: 'REPLACE_ME' });
    expect(partial.ok && partial.value.total).toBe(1);
    const exact = doc.findText({ text: 'REPLACE_ME', exact: true });
    expect(exact.ok && exact.value.total).toBe(0);
    const full = doc.findText({ text: 'REPLACE_ME_RUN', exact: true });
    expect(full.ok && full.value.total).toBe(1);
  });

  it('limit은 보고 개수만 자르고 total은 정확히 센다', () => {
    const doc = openDoc();
    const all = doc.findText({ text: 'e' });
    expect(all.ok).toBe(true);
    if (!all.ok) return;
    const capped = doc.findText({ text: 'e', limit: 3 });
    expect(capped.ok && capped.value.matches.length).toBe(3);
    expect(capped.ok && capped.value.total).toBe(all.value.total);
    expect(capped.ok && capped.value.truncated).toBe(true);
  });

  it('슬라이드를 지정하면 그 슬라이드만 본다', () => {
    const doc = openDoc();
    const result = doc.findText({ text: 'Office Standalone', slideIndex: 1 });
    expect(result.ok && result.value.total).toBe(1);
    const wrongSlide = doc.findText({ text: 'Office Standalone', slideIndex: 3 });
    expect(wrongSlide.ok && wrongSlide.value.total).toBe(0);
  });
});

describe('PPTX 텍스트 치환', () => {
  it('런 하나를 치환하면 그 파트만 바뀌고 재열기에서 확인된다', async () => {
    const doc = openDoc();
    const result = doc.replaceText({ find: 'Sprint', replace: 'Iteration' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.replacements).toHaveLength(1);
    expect(result.value.skipped).toEqual([]);
    expect(result.meta.changedParts).toEqual(['ppt/slides/slide3.xml']);

    const out = await doc.export();
    expect(changedParts(out)).toEqual(['ppt/slides/slide3.xml']);
    const reopened = PptxDocument.open(out);
    expect(reopened.findRuns('Sprint', { exact: false })).toHaveLength(0);
    expect(reopened.allRuns().some((run) => run.text === 'Iteration ')).toBe(true);
    expect(reopened.findText({ text: 'Iteration' }).ok).toBe(true);
    expect(reopened.validate().ok).toBe(true);
  });

  it('런의 서식(a:rPr)과 주변 바이트는 그대로 남는다', () => {
    const doc = openDoc();
    doc.replaceText({ find: 'Sprint', replace: 'Iteration' });
    const beforeXml = partText(unzipMap(INPUT).get('ppt/slides/slide3.xml')!);
    const afterXml = partText(unzipMap(doc.save()).get('ppt/slides/slide3.xml')!);
    const at = beforeXml.indexOf('Sprint');
    const textTagStart = beforeXml.lastIndexOf('<a:t', at);
    expect(afterXml.startsWith(beforeXml.slice(0, textTagStart))).toBe(true);
    expect(afterXml.endsWith(beforeXml.slice(at + 'Sprint'.length))).toBe(true);
    expect(afterXml).toContain('sz="1800" b="1"');
  });

  it('한 런 안의 여러 일치를 모두 바꾸고 maxReplacements로 제한할 수 있다', () => {
    const doc = openDoc();
    const result = doc.replaceText({ find: 'E', replace: 'X', maxReplacements: 2 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.replacements).toHaveLength(2);
    const run = doc.allRuns().find((entry) => entry.text.includes('RXPLAC'));
    expect(run?.text).toBe('RXPLACX_ME_RUN');

    const doc2 = openDoc();
    const all = doc2.replaceText({ find: 'E', replace: 'X' });
    expect(all.ok).toBe(true);
    if (!all.ok) return;
    expect(all.value.replacements.length).toBeGreaterThan(2);
    expect(doc2.allRuns().some((entry) => entry.text === 'RXPLACX_MX_RUN')).toBe(true);
  });

  it('런 경계를 넘는 매치는 건너뛰고 보고하며 문서를 바꾸지 않는다', () => {
    const doc = openDoc();
    const revision = doc.revision.revision;
    const result = doc.replaceText({ find: 'Sprint 32', replace: 'Iteration 33' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.replacements).toEqual([]);
    expect(result.value.skipped).toHaveLength(1);
    expect(result.value.skipped[0]).toMatchObject({
      slideIndex: 3,
      partName: 'ppt/slides/slide3.xml',
      reason: 'split-across-runs',
      count: 1,
    });
    expect(result.meta.changedParts).toEqual([]);
    expect(result.meta.revisionAfter).toBe(revision);
    expect(Array.from(doc.save())).toEqual(Array.from(INPUT));
  });

  it('crossRun: fail이면 UNSUPPORTED_FEATURE로 거부하고 아무것도 쓰지 않는다', () => {
    const doc = openDoc();
    const result = doc.replaceText({ find: 'Sprint 32', replace: 'X', crossRun: 'fail' });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('UNSUPPORTED_FEATURE');
    expect(result.meta.changedParts).toEqual([]);
    const run = doc.allRuns().find((entry) => entry.text === 'Sprint ');
    expect(run).toBeDefined();
  });

  it('같은 치환을 다시 실행하면 변경 0건이다(멱등)', () => {
    const doc = openDoc();
    expect(doc.replaceText({ find: 'Sprint', replace: 'Iteration' }).ok).toBe(true);
    const revision = doc.revision.revision;
    const second = doc.replaceText({ find: 'Sprint', replace: 'Iteration' });
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    expect(second.value.replacements).toEqual([]);
    expect(second.meta.changedParts).toEqual([]);
    expect(second.meta.revisionAfter).toBe(revision);
  });

  it('표 셀 런도 같은 규칙으로 치환된다(표 구조 유지)', async () => {
    const doc = openDoc();
    const result = doc.replaceText({ find: 'byte-identical unless targeted', replace: 'preserved cell text' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.replacements).toHaveLength(1);
    expect(result.meta.changedParts).toEqual(['ppt/slides/slide2.xml']);
    const reopened = PptxDocument.open(doc.save());
    const cells = reopened.allRuns().filter((run) => run.cell !== null);
    expect(cells).toHaveLength(15);
    expect(cells.some((run) => run.text === 'preserved cell text')).toBe(true);
  });

  it('스키마 위반과 표현 불가 값은 쓰기 전에 거부된다', () => {
    const doc = openDoc();
    const empty = doc.replaceText({ find: '', replace: 'x' });
    expect(empty.ok).toBe(false);
    if (!empty.ok) expect(empty.error.code).toBe('INVALID_REQUEST');

    const control = doc.replaceText({ find: 'Sprint', replace: 'bell\u0007' });
    expect(control.ok).toBe(false);
    if (!control.ok) expect(control.error.code).toBe('UNSUPPORTED_VALUE');
    expect(Array.from(doc.save())).toEqual(Array.from(INPUT));
  });

  it('없는 문자열은 성공·변경 0건으로 보고된다', () => {
    const doc = openDoc();
    const result = doc.replaceText({ find: '존재하지 않는 문자열', replace: 'x' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.replacements).toEqual([]);
    expect(result.meta.changedParts).toEqual([]);
  });
});
