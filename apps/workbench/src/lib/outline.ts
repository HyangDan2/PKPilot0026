import type { OfficeDocument } from './office';

/**
 * 일반 사용자 모드의 "문서 목록" — 시트·슬라이드·구역 이름만 보여 준다.
 *
 * 개발자 모드의 트리(`lib/tree.ts`)는 파트·OPC·pkref·런 주소까지 드러내므로, 일반 모드는
 * 별도의 단순 목록을 쓴다(WO-UI-0001 Phase 2 요구사항 3).
 */
export interface OutlineItem {
  readonly id: string;
  readonly label: string;
  readonly active: boolean;
}

/**
 * 엔진이 주는 구역 이름을 사용자 말로 바꾼다.
 * `header1.xml`·`footer2.xml` 같은 파트 파일명이 일반 화면에 나오면 안 된다(요구사항 3·11).
 */
export function friendlyGroupLabel(label: string): string {
  const part = label.match(/^(header|footer)(\d*)\.xml$/i);
  if (part !== null) {
    const kind = (part[1] ?? '').toLowerCase() === 'header' ? '머리말' : '바닥글';
    const index = part[2] === undefined || part[2] === '' || part[2] === '1' ? '' : ` ${part[2]}`;
    return `${kind}${index}`;
  }
  if (/^document\.xml$/i.test(label)) return '본문';
  return label;
}

export function xlsxOutline(
  workbook: { readonly sheets: ReadonlyArray<{ readonly name: string }> },
  sheetIndex: number,
): OutlineItem[] {
  return workbook.sheets.map((sheet, index) => ({
    id: `outline:sheet:${index}`,
    label: sheet.name,
    active: index === sheetIndex,
  }));
}

export function officeOutline(doc: OfficeDocument, groupIndex: number): OutlineItem[] {
  return doc.groups().map((group, index) => ({
    id: `outline:group:${index}`,
    label: friendlyGroupLabel(group.label),
    active: index === groupIndex,
  }));
}
