/**
 * WO-0004B 후속 — XML 숫자 문자 참조 디코딩 회귀.
 *
 * openpyxl은 비ASCII 텍스트를 `&#48264;&#54840;`처럼 숫자 문자 참조로 쓴다.
 * 파서가 이걸 풀지 않으면 워크벤치와 모델에 엔티티 문자열이 그대로 남는다
 * (실기기 라이브 확인에서 발견: `14-large-2000` 헤더가 `&#48264;&#54840;`로 표시).
 */
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../src/browser/engine.js';
import { exportWorkbookPackage, openWorkbookPackage, withBaseFingerprints } from '../src/browser/package.js';
import { decodeXmlCharRefs } from '../src/browser/xml.js';

const here = dirname(fileURLToPath(import.meta.url));
const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(resolve(here, `../../../fixtures/xlsx/golden/${name}.xlsx`)));

describe('XML 숫자 문자 참조', () => {
  it('10진·16진 참조와 일반 문자열을 푼다', () => {
    expect(decodeXmlCharRefs('&#48264;&#54840;')).toBe('번호');
    expect(decodeXmlCharRefs('&#xBC88;&#xD638;')).toBe('번호');
    expect(decodeXmlCharRefs('plain &#54637;&#47785; 1')).toBe('plain 항목 1');
    expect(decodeXmlCharRefs('&amp;는 그대로')).toBe('&amp;는 그대로');
    expect(decodeXmlCharRefs('잘못된 &#xZZ; 참조')).toBe('잘못된 &#xZZ; 참조');
  });

  it('openpyxl 골든 문서의 한글 헤더가 문자로 읽힌다', async () => {
    const opened = await openWorkbook(fixture('14-large-2000'), '14-large-2000.xlsx');
    const sheet = opened.workbook.sheets[0];
    expect(sheet?.rows[0]?.[0]?.value).toBe('번호');
    expect(sheet?.rows[0]?.[1]?.value).toBe('항목');
    expect(sheet?.rows[1]?.[1]?.value).toBe('항목 1');
  });

  it('편집·저장·재개방에서도 문자로 남는다(이중 인코딩 없음)', async () => {
    const bytes = fixture('13-unicode');
    const opened = await openWorkbook(bytes, '13-unicode.xlsx');
    expect(opened.workbook.sheets[0]?.rows[0]?.[0]?.value).toContain('한국어');
    const pkg = withBaseFingerprints(openWorkbookPackage(bytes, '13-unicode.xlsx', { structure: false }), opened.workbook);
    const report = await exportWorkbookPackage(pkg, opened.workbook, { fileName: '13-unicode.xlsx' });
    const reopened = await openWorkbook(report.bytes, '13-unicode.xlsx');
    expect(reopened.workbook.sheets[0]?.rows[0]?.[0]?.value).toContain('한국어');
    expect(String(reopened.workbook.sheets[0]?.rows[0]?.[0]?.value)).not.toContain('&#');
  });
});
