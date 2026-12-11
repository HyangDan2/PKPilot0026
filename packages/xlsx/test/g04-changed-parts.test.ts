/**
 * G04 (WO-0006A §3.1) — `meta.changedParts`는 실제로 바뀐 파트를 모두 보고해야 한다.
 *
 * sharedStrings가 없던 워크북에 처음 문자열 셀을 쓰면 엔진이 `xl/sharedStrings.xml`을 만들고
 * `[Content_Types].xml`에 Override를 추가한다. CC-03(`changedParts` 밖 파트는 입력과 바이트 동일)을
 * 지키려면 두 파트가 모두 changedParts에 있어야 한다.
 */
import { describe, expect, it } from 'vitest';

import { writeXlsxBrowser } from '../src/browser/writer.js';
import { XlsxDocument } from '../src/session.js';

function numericOnlyWorkbook() {
  return {
    meta: { title: 'G04', generator: 'pkpilot0026-test' },
    sheets: [
      {
        name: '수치',
        // 문자열이 하나도 없어야 sharedStrings 파트가 없는 입력이 된다(G04 재현 조건).
        rows: [
          [{ value: 1 }, { value: 10 }],
          [{ value: 2 }, { value: 20 }],
        ],
      },
    ],
  } as const;
}

describe('G04 — sharedStrings 신규 생성 시 changedParts', () => {
  it('문자열 셀 첫 쓰기에서 sharedStrings와 [Content_Types].xml을 함께 보고한다', async () => {
    const input = writeXlsxBrowser(structuredClone(numericOnlyWorkbook()) as never);
    const doc = XlsxDocument.open(input, { documentId: 'doc:g04' });
    const before = new Map(doc.inspect().parts.map((part) => [part.partName, part]));

    const result = await doc.setCellValue(doc.context(), { sheet: '수치', address: 'C2' }, { kind: 'string', value: '문자열' });
    expect(result.ok).toBe(true);
    const changed = result.ok ? result.meta.changedParts : [];
    expect(changed).toContain('xl/sharedStrings.xml');
    expect(changed).toContain('[Content_Types].xml');

    // CC-03 — changedParts 밖 파트는 열 때와 바이트 동일이어야 한다.
    const output = await doc.export();
    const reopened = XlsxDocument.open(output, { documentId: 'doc:g04' });
    const after = new Map(reopened.inspect().parts.map((part) => [part.partName, part]));
    for (const [name, part] of after) {
      if (changed.includes(name)) continue;
      const previous = before.get(name);
      expect(previous, name).toBeDefined();
      expect(part.bytes, name).toBe(previous?.bytes);
      expect(part.sha256, name).toBe(previous?.sha256);
    }
  });

  it('같은 값을 두 번 쓰면 changedParts가 비어 있다(과다 보고 없음)', async () => {
    const input = writeXlsxBrowser(structuredClone(numericOnlyWorkbook()) as never);
    const doc = XlsxDocument.open(input, { documentId: 'doc:g04b' });
    const request = { sheet: '수치', address: 'C3' } as const;
    const first = await doc.setCellValue(doc.context(), request, { kind: 'string', value: '같은 값' });
    expect(first.ok).toBe(true);
    const second = await doc.setCellValue(doc.context(), request, { kind: 'string', value: '같은 값' });
    expect(second.ok).toBe(true);
    expect(second.ok ? second.meta.changedParts : ['<실패>']).toEqual([]);
  });
});
