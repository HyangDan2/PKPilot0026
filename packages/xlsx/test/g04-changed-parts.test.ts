/**
 * G04 (WO-0006A §3.1) — `meta.changedParts`는 실제로 바뀐 파트를 모두 보고해야 한다.
 *
 * R1.1 계약 §2.1(3) 공유 문자열 규칙(B 공동 확인): `xl/sharedStrings.xml`은 재정렬·재번호하지
 * 않으며 아예 쓰지 않는다. 다시 쓴 시트의 문자열 셀은 `inlineStr`로 기록해 다른 시트의 `t="s"`
 * 인덱스를 보존한다(R1.0 세션 경로의 sharedStrings 밀림 결함 제거). 따라서 문자열이 없던
 * 워크북에 첫 문자열을 써도 `xl/sharedStrings.xml`·`[Content_Types].xml`은 바뀌지 않고 시트 파트만
 * `changedParts`에 들어간다. (R1.0 기대값 "첫 문자열 쓰기에서 sharedStrings 생성"은 이 규칙으로 대체.)
 */
import { describe, expect, it } from 'vitest';

import { strFromU8 } from 'fflate';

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

async function partBytesOf(doc: XlsxDocument, name: string): Promise<Uint8Array | null> {
  const ctx = doc.context();
  return (await ctx.parts.hasPart(name)) ? ctx.parts.readPart(name) : null;
}

describe('G04 — 첫 문자열 쓰기: sharedStrings를 만들지 않고 시트 파트만 바꾼다', () => {
  it('시트 파트만 changedParts에 들어가고 sharedStrings·[Content_Types].xml은 생기지 않는다', async () => {
    const input = writeXlsxBrowser(structuredClone(numericOnlyWorkbook()) as never);
    const doc = XlsxDocument.open(input, { documentId: 'doc:g04' });
    const before = new Map(doc.inspect().parts.map((part) => [part.partName, part]));

    const result = await doc.setCellValue(doc.context(), { sheet: '수치', address: 'C2' }, { kind: 'string', value: '문자열' });
    expect(result.ok).toBe(true);
    const changed = result.ok ? result.meta.changedParts : [];
    expect(changed).toEqual(['xl/worksheets/sheet1.xml']);
    expect(changed).not.toContain('xl/sharedStrings.xml');
    expect(changed).not.toContain('[Content_Types].xml');

    // CC-03 — changedParts 밖 파트는 열 때와 바이트 동일이어야 한다.
    const output = await doc.export();
    const reopened = XlsxDocument.open(output, { documentId: 'doc:g04' });
    const after = new Map(reopened.inspect().parts.map((part) => [part.partName, part]));
    expect(after.has('xl/sharedStrings.xml')).toBe(false);
    for (const [name, part] of after) {
      if (changed.includes(name)) continue;
      const previous = before.get(name);
      expect(previous, name).toBeDefined();
      expect(part.bytes, name).toBe(previous?.bytes);
      expect(part.sha256, name).toBe(previous?.sha256);
    }
    // 다시 쓴 시트는 inlineStr이고 재개방 값이 같다.
    const sheetXml = strFromU8(output);
    void sheetXml;
    const sheetPart = await partBytesOf(reopened, 'xl/worksheets/sheet1.xml');
    expect(sheetPart).not.toBeNull();
    expect(strFromU8(sheetPart as Uint8Array)).toContain('t="inlineStr"');
    expect(strFromU8(sheetPart as Uint8Array)).toContain('문자열');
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
