/**
 * 공통 문서 탐색기 트리 — B205.
 *
 * XLSX(`Workbook → Sheet → Range/Merge/Cell/보존 파트`),
 * PPTX(`Presentation → Slide → Shape/Table/Picture/Chart`),
 * DOCX(`Document → 구역 → Paragraph/Run/Table 셀`)를 같은 노드 모양으로 만든다.
 * 각 노드는 검사기 대상(`InspectTarget`)을 들고 있어 클릭 → 속성 확인이 바로 이어진다.
 */
import { cellAddress, classifyPreservedParts, isFormula, mergesOf, rangeAddress } from '@pkpilot0026/xlsx';
import type { Sheet, Workbook, WorkbookPackage } from '@pkpilot0026/xlsx';

import type { InspectTarget } from './inspect';
import type { OfficeDocument } from './office';

export type TreeNodeKind =
  | 'workbook'
  | 'sheet'
  | 'range'
  | 'cell'
  | 'merge'
  | 'part'
  | 'group'
  | 'slide'
  | 'shape'
  | 'table'
  | 'picture'
  | 'chart'
  | 'paragraph'
  | 'run'
  | 'image';

export interface TreeNode {
  readonly id: string;
  readonly label: string;
  readonly kind: TreeNodeKind;
  readonly meta?: string;
  readonly hint?: string;
  /** `pkref1:` 안정 객체 참조(엔진 인벤토리에서). */
  readonly ref?: string;
  readonly target?: InspectTarget;
  /** 클릭 시 그 시트를 연다(XLSX). */
  readonly sheetIndex?: number;
  readonly children?: readonly TreeNode[];
}

const MAX_CHILDREN = 40;

function usedRangeOf(sheet: Sheet): string {
  let lastRow = 0;
  let lastColumn = 0;
  sheet.rows.forEach((row, rowIndex) => {
    row.forEach((cell, columnIndex) => {
      if (cell.value === null) return;
      lastRow = Math.max(lastRow, rowIndex);
      lastColumn = Math.max(lastColumn, columnIndex);
    });
  });
  return rangeAddress({ from: { row: 0, column: 0 }, to: { row: lastRow, column: lastColumn } });
}

function xlsxSheetChildren(sheet: Sheet, pkg: WorkbookPackage | null): TreeNode[] {
  const children: TreeNode[] = [];
  const used = usedRangeOf(sheet);
  children.push({
    id: `xlsx:sheet:${sheet.name}:range`,
    label: `사용 범위 ${used}`,
    kind: 'range',
    meta: `${sheet.rows.length}행`,
    target: { format: 'xlsx', kind: 'range', sheet: sheet.name, address: used },
  });

  const merges = mergesOf(sheet).slice(0, 10);
  for (const merge of merges) {
    children.push({
      id: `xlsx:sheet:${sheet.name}:merge:${merge.reference}`,
      label: `병합 ${merge.reference}`,
      kind: 'merge',
      target: { format: 'xlsx', kind: 'merge', sheet: sheet.name, address: merge.reference },
    });
  }

  const formulas: TreeNode[] = [];
  sheet.rows.forEach((row, rowIndex) => {
    row.forEach((cell, columnIndex) => {
      if (!isFormula(cell.value) || formulas.length >= 20) return;
      const address = cellAddress(rowIndex, columnIndex);
      formulas.push({
        id: `xlsx:sheet:${sheet.name}:cell:${address}`,
        label: address,
        kind: 'cell',
        meta: `=${cell.value.formula}`,
        hint: cell.value.result === undefined ? '결과 없음' : String(cell.value.result),
        target: { format: 'xlsx', kind: 'range', sheet: sheet.name, address },
      });
    });
  });
  if (formulas.length > 0) {
    children.push({
      id: `xlsx:sheet:${sheet.name}:formulas`,
      label: '수식',
      kind: 'group',
      meta: `${formulas.length}개`,
      children: formulas,
    });
  }

  if (pkg !== null) {
    for (const group of classifyPreservedParts(pkg)) {
      children.push({
        id: `xlsx:sheet:${sheet.name}:parts:${group.kind}`,
        label: group.kind === 'chart' ? '차트' : group.kind === 'image' ? '그림' : group.kind === 'table' ? '표' : group.kind,
        kind: group.kind === 'image' ? 'picture' : group.kind === 'chart' ? 'chart' : 'part',
        meta: `${group.partNames.length}개 · 보존`,
        children: group.partNames.slice(0, 10).map((partName) => ({
          id: `xlsx:part:${partName}`,
          label: partName.split('/').pop() ?? partName,
          kind: 'part',
          meta: '바이트 보존',
          target: { format: 'xlsx', kind: 'part', partName, partKind: group.kind },
        })),
      });
    }
  }
  return children;
}

export function buildXlsxTree(
  workbook: Workbook,
  pkg: WorkbookPackage | null,
  activeSheetIndex: number,
): TreeNode[] {
  const sheets: TreeNode[] = workbook.sheets.slice(0, MAX_CHILDREN).map((sheet, index) => ({
    id: `xlsx:sheet:${sheet.name}`,
    label: sheet.name,
    kind: 'sheet',
    meta: `${sheet.rows.length}행${pkg === null ? '' : ''}`,
    sheetIndex: index,
    target: { format: 'xlsx', kind: 'sheet', sheet: sheet.name },
    children: index === activeSheetIndex ? xlsxSheetChildren(sheet, pkg) : undefined,
  }));
  return [
    {
      id: 'xlsx:root',
      label: '워크북',
      kind: 'workbook',
      meta: `${workbook.sheets.length}시트`,
      target: { format: 'xlsx', kind: 'workbook' },
      children: sheets,
    },
  ];
}

function paragraphsOf(doc: OfficeDocument, groupIndex: number): TreeNode[] {
  const runs = doc.runs(groupIndex);
  const byParagraph = new Map<number, typeof runs>();
  for (const run of runs) {
    if (run.cell !== null) continue;
    const bucket = byParagraph.get(run.paragraphIndex) ?? [];
    bucket.push(run);
    byParagraph.set(run.paragraphIndex, bucket);
  }
  return [...byParagraph.entries()].slice(0, MAX_CHILDREN).map(([paragraph, paragraphRuns]) => ({
    id: `docx:${groupIndex}:p:${paragraph}`,
    label: `문단 ${paragraph + 1}`,
    kind: 'paragraph' as const,
    meta: `${paragraphRuns.length}런`,
    target: { format: 'docx', kind: 'paragraph', partName: paragraphRuns[0]?.partName ?? '', paragraph } as const,
    children: paragraphRuns.slice(0, 10).map((run) => ({
      id: `docx:${groupIndex}:p:${paragraph}:r:${run.runIndex}`,
      label: `런 ${run.runIndex + 1}`,
      kind: 'run' as const,
      meta: run.text.slice(0, 24),
      target: {
        format: 'docx' as const,
        kind: 'run' as const,
        partName: run.partName,
        paragraph,
        run: run.runIndex,
      },
    })),
  }));
}

function tablesOf(doc: OfficeDocument, groupIndex: number): TreeNode[] {
  type TableRun = ReturnType<OfficeDocument['runs']>[number] & { cell: NonNullable<ReturnType<OfficeDocument['runs']>[number]['cell']> };
  const runs = doc
    .runs(groupIndex)
    .filter((run): run is TableRun => run.cell !== null && run.cell !== undefined);
  const byTable = new Map<number, TableRun[]>();
  for (const run of runs) {
    const bucket = byTable.get(run.cell.table) ?? [];
    bucket.push(run);
    byTable.set(run.cell.table, bucket);
  }
  return [...byTable.entries()].slice(0, 10).map(([table, tableRuns]) => ({
    id: `docx:${groupIndex}:table:${table}`,
    label: `표 ${table + 1}`,
    kind: 'table' as const,
    meta: `${tableRuns.length}셀 런`,
    children: tableRuns.slice(0, 20).map((run) => ({
      id: `docx:${groupIndex}:table:${table}:${String(run.cell?.row)}:${String(run.cell?.col)}:${run.runIndex}`,
      label: `${String((run.cell?.row ?? 0) + 1)}행 ${String((run.cell?.col ?? 0) + 1)}열`,
      kind: 'run' as const,
      meta: run.text.slice(0, 20),
      target: {
        format: 'docx' as const,
        kind: 'run' as const,
        partName: run.partName,
        paragraph: run.paragraphIndex,
        run: run.runIndex,
      },
    })),
  }));
}

export function buildOfficeTree(doc: OfficeDocument): TreeNode[] {
  if (doc.kind === 'pptx') {
    const objects = doc.objects();
    const refOf = (kind: string, locator: Record<string, unknown>): string | undefined =>
      objects.find(
        (object) =>
          object.object.kind === kind &&
          (locator['slideIndex'] === undefined || Number(object.object.locator['slideIndex']) === Number(locator['slideIndex'])) &&
          (locator['shapeId'] === undefined ||
            String(object.object.locator['shapeId'] ?? object.object.objectId ?? '') === String(locator['shapeId'] ?? '')),
      )?.ref ?? undefined;
    const slides: TreeNode[] = doc.slides().slice(0, MAX_CHILDREN).map((slide) => {
      // pkref1 로케이터의 `slideIndex`는 엔진 주소(position, 1부터)다 — 화면 인덱스가 아니다(F4).
      const slideRef = refOf('slide', { slideIndex: slide.position });
      return {
        id: `pptx:slide:${slide.index}`,
        label: slide.label,
        kind: 'slide',
        meta: `도형 ${slide.shapeCount} · 런 ${slide.runCount}`,
        ...(slideRef === undefined ? {} : { ref: slideRef }),
        target: { format: 'pptx', kind: 'slide', index: slide.index },
        children: doc.shapes(slide.index).slice(0, MAX_CHILDREN).map((shape) => {
          const ref = refOf('shape', { slideIndex: slide.position, shapeId: shape.shapeId });
          return {
            id: `pptx:slide:${slide.index}:shape:${shape.shapeId}`,
            label: shape.name ?? `도형 ${shape.shapeId}`,
            kind: shape.table !== null ? 'table' : shape.elementKind === 'picture' ? 'picture' : shape.elementKind === 'graphicFrame' ? 'chart' : 'shape',
            meta: shape.table !== null ? `${shape.table.rows}×${shape.table.cols} 표` : shape.elementKind,
            ...(shape.text === '' ? {} : { hint: shape.text.slice(0, 24) }),
            ...(ref === undefined ? {} : { ref }),
            target: { format: 'pptx', kind: 'shape', index: slide.index, shapeId: shape.shapeId },
          };
        }),
      };
    });
    return [
      {
        id: 'pptx:root',
        label: '프레젠테이션',
        kind: 'workbook',
        meta: `${doc.slides().length}슬라이드`,
        children: slides,
      },
    ];
  }

  const groups: TreeNode[] = doc.groups().slice(0, 20).map((group) => ({
    id: `docx:group:${group.index}`,
    label: group.label,
    kind: 'part',
    meta: `${group.runCount}런`,
    target: { format: 'docx', kind: 'part', partName: group.partName },
    children: [...paragraphsOf(doc, group.index), ...tablesOf(doc, group.index)],
  }));

  const images: TreeNode[] = doc.inventory.parts
    .filter((part) => part.partName.startsWith('word/media/'))
    .slice(0, 10)
    .map((part) => ({
      id: `docx:image:${part.partName}`,
      label: part.partName.split('/').pop() ?? part.partName,
      kind: 'image',
      meta: '보존',
      target: { format: 'docx', kind: 'image', partName: part.partName },
    }));

  const headerFooters: TreeNode[] = doc
    .objects()
    .filter((object) => object.object.kind === 'headerFooter')
    .slice(0, 10)
    .map((object) => ({
      id: `docx:hf:${object.object.partName}`,
      label: object.object.partName.split('/').pop() ?? object.object.partName,
      kind: 'part' as const,
      meta: '머리글/바닥글',
      ...(object.ref === undefined ? {} : { ref: object.ref }),
      target: { format: 'docx' as const, kind: 'part' as const, partName: object.object.partName },
    }));

  return [
    {
      id: 'docx:root',
      label: '문서',
      kind: 'workbook',
      meta: `${doc.groups().length}구역`,
      children: [
        ...groups,
        ...(headerFooters.length === 0
          ? []
          : [{ id: 'docx:hf', label: '머리글/바닥글', kind: 'group' as const, meta: `${headerFooters.length}개`, children: headerFooters }]),
        ...(images.length === 0 ? [] : [{ id: 'docx:images', label: '그림', kind: 'group' as const, meta: `${images.length}개 · 보존`, children: images }]),
      ],
    },
  ];
}
