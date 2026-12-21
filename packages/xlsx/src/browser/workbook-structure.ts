/**
 * `xl/workbook.xml` 시트 구조 교정 — Duet D-6 / L-1.
 *
 * `exportWorkbookPackage`는 원래 `<sheets>` 블록만 다시 썼다. 그래서 시트를 중간에 추가하거나
 * 삭제하면 인덱스 기반 참조가 어긋났다:
 *  - `<definedNames><definedName localSheetId="N">` — 삭제된 시트 범위 이름이 이웃 시트로 옮겨 붙거나
 *    범위를 벗어난다.
 *  - `<bookViews><workbookView activeTab firstSheet>` — 없는 시트를 가리키거나 활성 탭이 밀린다.
 *
 * 이 모듈은 원본 `workbook.xml`과 **옛 시트 목록·새 시트 목록**을 받아, 나머지 바이트를 그대로
 * 둔 채 필요한 속성·요소만 고친다(전면 재작성 금지).
 *
 * 매핑 규칙(결정적):
 *  - 옛 시트 i → 새 목록에서 같은 `partName`의 위치. 없으면 삭제(-1).
 *  - `localSheetId == -1`(삭제된 시트)인 `<definedName>`은 제거한다(시트 범위 이름은 시트에 속한다).
 *  - `localSheetId`가 유효한 옛 인덱스면 새 인덱스로 재매핑한다(삽입은 +1, 삭제는 -1).
 *  - `workbookView@activeTab`·`@firstSheet`는 새 인덱스로 옮기고, 삭제된 시트를 가리켰으면 같은
 *    위치의 다음 시트(없으면 마지막 시트)로 클램프한다.
 */
import type { SheetPartRef } from './package.js';

export interface WorkbookStructureFixResult {
  readonly xml: string;
  /** 시트와 함께 제거된 시트 범위 definedName 수. */
  readonly removedDefinedNames: number;
  /** `localSheetId`가 재매핑된 definedName 수. */
  readonly remappedDefinedNames: number;
  /** `activeTab`/`firstSheet`가 보정된 workbookView 속성 수. */
  readonly adjustedViewAttributes: number;
  /** 옛→새 인덱스 매핑(-1 = 삭제). */
  readonly mapping: readonly number[];
}

function indexMapping(oldRefs: readonly SheetPartRef[], newRefs: readonly SheetPartRef[]): number[] {
  return oldRefs.map((oldRef) => {
    const byPart = newRefs.findIndex((ref) => ref.partName === oldRef.partName);
    if (byPart >= 0) return byPart;
    return -1;
  });
}

function isIdentityMapping(mapping: readonly number[], oldCount: number, newCount: number): boolean {
  if (oldCount !== newCount) return false;
  return mapping.every((value, index) => value === index);
}

function patchDefinedNames(
  xml: string,
  mapping: readonly number[],
): { xml: string; removed: number; remapped: number } {
  const blockPattern = /<definedNames\b[^>]*>[\s\S]*?<\/definedNames>/;
  const selfClosing = /<definedNames\b[^>]*\/>/;
  const blockMatch = blockPattern.exec(xml) ?? selfClosing.exec(xml);
  if (blockMatch === null) return { xml, removed: 0, remapped: 0 };
  const block = blockMatch[0];
  if (selfClosing.test(block)) return { xml, removed: 0, remapped: 0 };

  let removed = 0;
  let remapped = 0;
  const elementPattern = /<definedName\b[^>]*?(?:\/>|>[\s\S]*?<\/definedName>)/g;
  const kept: string[] = [];
  let lastIndex = 0;
  const elements: string[] = [];
  for (const match of block.matchAll(elementPattern)) {
    elements.push(match[0]);
    lastIndex = (match.index ?? 0) + match[0].length;
  }
  void lastIndex;
  for (const element of elements) {
    const openTag = /^<definedName\b[^>]*>/.exec(element)?.[0] ?? /^<definedName\b[^>]*\/>/.exec(element)?.[0] ?? element;
    const localSheetId = /\blocalSheetId\s*=\s*"(\d+)"/.exec(openTag);
    if (localSheetId === null) {
      kept.push(element);
      continue;
    }
    const oldIndex = Number(localSheetId[1]);
    const newIndex = oldIndex >= 0 && oldIndex < mapping.length ? (mapping[oldIndex] ?? -1) : -1;
    if (newIndex < 0) {
      removed += 1;
      continue;
    }
    if (newIndex !== oldIndex) {
      const openEnd = element.indexOf('>') + 1;
      const patchedOpen = openTag.replace(/\blocalSheetId\s*=\s*"\d+"/, `localSheetId="${newIndex}"`);
      kept.push(`${patchedOpen}${element.slice(openEnd)}`);
      remapped += 1;
      continue;
    }
    kept.push(element);
  }
  if (removed === 0 && remapped === 0) return { xml, removed: 0, remapped: 0 };
  if (kept.length === 0) {
    return { xml: xml.replace(block, ''), removed, remapped };
  }
  const openMatch = /^<definedNames\b[^>]*>/.exec(block)?.[0] ?? '<definedNames>';
  const nextBlock = `${openMatch}${kept.join('')}</definedNames>`;
  return { xml: xml.replace(block, nextBlock), removed, remapped };
}

function patchWorkbookViews(
  xml: string,
  mapping: readonly number[],
  oldCount: number,
  newCount: number,
): { xml: string; adjusted: number } {
  let adjusted = 0;
  const next = xml.replace(/<workbookView\b[^>]*>/g, (tag) => {
    let patched = tag;
    for (const attribute of ['activeTab', 'firstSheet'] as const) {
      const match = new RegExp(`\\b${attribute}\\s*=\\s*"(\\d+)"`).exec(patched);
      if (match === null) continue;
      const value = Number(match[1]);
      let mapped: number;
      if (value >= 0 && value < oldCount) {
        const candidate = mapping[value] ?? -1;
        mapped = candidate >= 0 ? candidate : Math.min(value, newCount - 1);
      } else {
        mapped = Math.min(Math.max(value, 0), newCount - 1);
      }
      if (mapped !== value) {
        patched = patched.replace(new RegExp(`(\\b${attribute}\\s*=\\s*")\\d+(")`), `$1${mapped}$2`);
        adjusted += 1;
      }
    }
    return patched;
  });
  return { xml: next, adjusted };
}

/**
 * 시트 구조 변경 뒤 `xl/workbook.xml`에서 `<sheets>` 밖의 인덱스 기반 참조를 교정한다.
 * 매핑이 항등이면(이름 변경·내용 편집) 원본 XML을 한 바이트도 바꾸지 않는다.
 */
export function applyWorkbookStructureFixes(
  originalXml: string,
  oldRefs: readonly SheetPartRef[],
  newRefs: readonly SheetPartRef[],
): WorkbookStructureFixResult {
  const mapping = indexMapping(oldRefs, newRefs);
  if (isIdentityMapping(mapping, oldRefs.length, newRefs.length) || newRefs.length === 0) {
    return { xml: originalXml, removedDefinedNames: 0, remappedDefinedNames: 0, adjustedViewAttributes: 0, mapping };
  }
  const defined = patchDefinedNames(originalXml, mapping);
  const views = patchWorkbookViews(defined.xml, mapping, oldRefs.length, newRefs.length);
  return {
    xml: views.xml,
    removedDefinedNames: defined.removed,
    remappedDefinedNames: defined.remapped,
    adjustedViewAttributes: views.adjusted,
    mapping,
  };
}

