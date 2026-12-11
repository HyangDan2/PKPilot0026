/**
 * A005 — 기존 DOCX 편집 보존.
 *
 * 픽스처(`fixtures/docx/complex-report.docx`)는 23파트: 문단 11, 표 5×3, 섹션 2,
 * 머리글 3 + 바닥글 1, 이미지 1, 스타일 31(커스텀 Callout 포함), 번호매기기, 각주/미주,
 * customXml, 썸네일. 편집은 `w:t` 런 내부만 건드린다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';
import { DocxDocument } from '@pkpilot0026/docx';

const FIXTURE = new URL('../../../fixtures/docx/complex-report.docx', import.meta.url);
const INPUT = new Uint8Array(readFileSync(fileURLToPath(FIXTURE)));

function openDoc(): DocxDocument {
  return DocxDocument.open(INPUT);
}

describe('DOCX 보존 편집 — 기준선', () => {
  it('본문·머리글·바닥글을 관계 그래프로 해석한다', () => {
    const doc = openDoc();
    expect(doc.bodyPartName).toBe('word/document.xml');
    const parts = doc.headerFooterParts().sort();
    expect(parts).toEqual(
      expect.arrayContaining(['word/header1.xml', 'word/header2.xml', 'word/header3.xml', 'word/footer1.xml']),
    );
    const validation = doc.validate();
    expect(validation.ok).toBe(true);
    expect(validation.stats.parts).toBe(23);
  });
});

describe('DOCX 보존 편집 — 대상 런만 바뀐다', () => {
  it('문단 런 편집: word/document.xml만 변경되고 22/23 파트가 바이트 동일하다', async () => {
    const doc = openDoc();
    const target = doc.findRuns('REPLACE_ME_DOCX');
    expect(target).toHaveLength(1);

    const result = doc.setText({
      kind: 'paragraph',
      paragraphIndex: target[0]!.paragraphIndex,
      runIndex: target[0]!.runIndex,
      text: '수정된 문단 런 & <tag>',
      expectedText: 'REPLACE_ME_DOCX',
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual(['word/document.xml']);

    // No-op이 아닌 편집은 원본 수정 파트를 보존한다.
    const diff = diffManifests(buildManifest(unzipMap(INPUT)), buildManifest(unzipMap(doc.save())));
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
    expect(diff.changed).toEqual(['word/document.xml']);
    expect(diff.unchanged).toHaveLength(22);

    const reopened = DocxDocument.open(await doc.export());
    expect(reopened.findRuns('수정된 문단 런 & <tag>')).toHaveLength(1);
  });

  it('표 셀 편집은 형제 셀과 표 구조를 그대로 둔다', () => {
    const doc = openDoc();
    const cellRuns = doc.runs().filter((run) => run.cell?.table === 0 && run.cell.row === 4 && run.cell.col === 0);
    const index = cellRuns.findIndex((run) => run.text === 'CELL_TARGET');
    expect(index).toBeGreaterThanOrEqual(0);

    const result = doc.setText({ kind: 'tableCell', table: 0, row: 4, col: 0, runIndex: index, text: '셀 수정됨' });
    expect(result.ok).toBe(true);
    const diff = diffManifests(buildManifest(unzipMap(INPUT)), buildManifest(unzipMap(doc.save())));
    expect(diff.changed).toEqual(['word/document.xml']);
    expect(doc.runs().filter((run) => run.cell?.table === 0)).toHaveLength(15);
  });

  it('머리글은 파트 주소로만 편집되고 본문·다른 섹션 머리글은 그대로다', () => {
    const doc = openDoc();
    const result = doc.setText({
      kind: 'paragraph',
      partName: 'word/header1.xml',
      paragraphIndex: 0,
      runIndex: 0,
      text: 'PKPilot0026 · WO-0000A (검증)',
    });
    expect(result.ok).toBe(true);
    const diff = diffManifests(buildManifest(unzipMap(INPUT)), buildManifest(unzipMap(doc.save())));
    expect(diff.changed).toEqual(['word/header1.xml']);
  });

  it('변경이 없으면 export()는 원본 바이트를 그대로 돌려준다', async () => {
    const doc = openDoc();
    const out = await doc.export();
    expect(Array.from(out)).toEqual(Array.from(INPUT));
  });
});

describe('DOCX 보존 편집 — 오류 계약', () => {
  it('잘못된 파트·대상·값·리비전은 파트를 건드리지 않는다', () => {
    const doc = openDoc();

    const badPart = doc.setText({ kind: 'paragraph', partName: 'word/nope.xml', paragraphIndex: 0, runIndex: 0, text: 'x' });
    expect(badPart.ok).toBe(false);
    if (!badPart.ok) expect(badPart.error.code).toBe('PART_NOT_FOUND');

    const badTarget = doc.setText({ kind: 'paragraph', paragraphIndex: 999, runIndex: 0, text: 'x' });
    expect(badTarget.ok).toBe(false);
    if (!badTarget.ok) expect(badTarget.error.code).toBe('TARGET_NOT_FOUND');

    const target = doc.findRuns('REPLACE_ME_DOCX')[0]!;
    const badValue = doc.setText({
      kind: 'paragraph',
      paragraphIndex: target.paragraphIndex,
      runIndex: target.runIndex,
      text: 'nul\u0000byte',
    });
    expect(badValue.ok).toBe(false);
    if (!badValue.ok) expect(badValue.error.code).toBe('UNSUPPORTED_VALUE');

    const stale = doc.setText({
      kind: 'paragraph',
      paragraphIndex: target.paragraphIndex,
      runIndex: target.runIndex,
      text: 'x',
      expectedText: 'nope',
    });
    expect(stale.ok).toBe(false);
    if (!stale.ok) expect(stale.error.code).toBe('STALE_REVISION');

    const diff = diffManifests(buildManifest(unzipMap(INPUT)), buildManifest(unzipMap(doc.save())));
    expect(diff).toMatchObject({ added: [], removed: [], changed: [], identicalPayload: true });
  });

  it('같은 값으로 두 번 쓰면 두 번째는 변경 0건이다', () => {
    const doc = openDoc();
    const target = doc.findRuns('REPLACE_ME_DOCX')[0]!;
    const request = {
      kind: 'paragraph' as const,
      paragraphIndex: target.paragraphIndex,
      runIndex: target.runIndex,
      text: '1차',
    };
    expect(doc.setText(request).ok).toBe(true);
    const second = doc.setText(request);
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    expect(second.meta.changedParts).toEqual([]);
    expect(second.meta.revisionAfter).toBe(second.meta.revisionBefore);
  });
});

describe('DOCX 보존 편집 — 인벤토리', () => {
  it('inspect()가 파트·객체·미지원 기능을 보고한다', () => {
    const doc = openDoc();
    const inventory = doc.inspect();
    expect(inventory.parts).toHaveLength(23);
    expect(inventory.objects.length).toBeGreaterThan(20);
    expect(inventory.unsupported.map((entry) => entry.feature)).toEqual(
      expect.arrayContaining(['media.image', 'footnote.text', 'customXml.item', 'numbering.definition']),
    );
    expect(inventory.validation.ok).toBe(true);
  });
});
