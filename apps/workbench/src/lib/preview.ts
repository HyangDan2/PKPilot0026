/**
 * 미리보기 모델 — B305(PPTX)·B306(XLSX 보조)·B307(DOCX) + R1.2 B-2 렌더링 충실도.
 *
 * 엔진은 "객체·런"을 주지만 화면이 필요로 하는 것은 **배치된 페이지**다. 이 모듈은
 * 슬라이드 도형을 인치 좌표로, DOCX 런을 문단·표 블록으로 옮긴다. 표현할 수 없는
 * 요소(그림 바이트·차트·SmartArt 등)는 숨기지 않고 `unsupported`로 **명시**한다.
 *
 * R1.2 B-2(현 103함수 범위): 런 경계와 문단 스타일(`w:pStyle`)을 화면 모델에 보존하고,
 * 표 셀 안 여러 문단을 줄바꿈으로 이어 표시한다. 런 서식(굵게·글꼴·색) 자체는
 * 계약 v1.2.0 읽기 전용 inspect 표면이 생기기 전까지 엔진이 노출하지 않는다.
 */
import { strFromU8 } from 'fflate';
import { readZip } from '@pkpilot0026/xlsx';

import type { OfficeDocument } from './office';

export interface PreviewTextRun {
  readonly text: string;
  /** 같은 문단 안에서 서식이 다른 조각인지(화면에서는 이어 붙인다). */
  readonly paragraph: number;
}

export interface PreviewTable {
  readonly rows: number;
  readonly cols: number;
  readonly cells: readonly (readonly string[])[];
}

export interface SlideParagraph {
  readonly text: string;
  /** 엔진이 준 런 경계 그대로 — 화면은 각 런을 별도 span으로 그려 다중 런을 드러낸다. */
  readonly runs: readonly string[];
}

export type SlideItemKind = 'text' | 'table' | 'picture' | 'chart' | 'connector' | 'group' | 'shape';

export interface SlideItem {
  readonly shapeId: string;
  readonly elementKind?: string;
  readonly kind: SlideItemKind;
  readonly name: string | null;
  /** 인치 단위. */
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  /** 도 단위 회전(엔진 `geometry.rotation`). */
  readonly rotation: number;
  /** 도형 안 문단 수(인라인 편집 주소·본문 유무 판정). */
  readonly paragraphCount: number;
  readonly text: string;
  /** 문단별 텍스트와 런 경계(비표 도형). */
  readonly paragraphs?: readonly SlideParagraph[];
  readonly table?: PreviewTable;
  readonly placeholder: boolean;
}

export interface SlidePreview {
  readonly widthIn: number;
  readonly heightIn: number;
  readonly items: readonly SlideItem[];
  readonly unsupported: readonly { readonly label: string; readonly count: number }[];
  readonly withoutGeometry: number;
}

const EMU_PER_INCH = 914_400;
const DEFAULT_WIDTH_IN = 12191695 / EMU_PER_INCH;
const DEFAULT_HEIGHT_IN = 6858000 / EMU_PER_INCH;

/** `ppt/presentation.xml`의 `p sldSz`를 읽는다(없으면 16:9 기본값). */
export function readSlideSize(bytes: Uint8Array | null): { widthIn: number; heightIn: number } {
  if (bytes === null) return { widthIn: DEFAULT_WIDTH_IN, heightIn: DEFAULT_HEIGHT_IN };
  try {
    const archive = readZip(bytes);
    const entry = archive.entries.find((candidate) => candidate.name === 'ppt/presentation.xml');
    if (entry === undefined) return { widthIn: DEFAULT_WIDTH_IN, heightIn: DEFAULT_HEIGHT_IN };
    const match = /<p:sldSz\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(strFromU8(entry.data));
    if (match === null) return { widthIn: DEFAULT_WIDTH_IN, heightIn: DEFAULT_HEIGHT_IN };
    return { widthIn: Number(match[1]) / EMU_PER_INCH, heightIn: Number(match[2]) / EMU_PER_INCH };
  } catch {
    return { widthIn: DEFAULT_WIDTH_IN, heightIn: DEFAULT_HEIGHT_IN };
  }
}

interface TableRun {
  readonly shapeId?: string;
  readonly paragraphIndex?: number;
  readonly cell?: { readonly table: number; readonly row: number; readonly col: number } | null;
  readonly text: string;
}

function tableForRuns(runs: readonly TableRun[], shapeId: string, size: { rows: number; cols: number }): PreviewTable {
  // 셀 안 문단 순서를 보존한다 — 한 셀에 문단이 여럿이면 줄바꿈으로 잇는다.
  const cells: Array<Array<Map<number, string>>> = Array.from({ length: size.rows }, () =>
    Array.from({ length: size.cols }, () => new Map<number, string>()),
  );
  for (const run of runs) {
    if (run.shapeId !== shapeId || run.cell === null || run.cell === undefined) continue;
    const row = cells[run.cell.row];
    if (row === undefined) continue;
    const cell = row[run.cell.col];
    if (cell === undefined) continue;
    const paragraph = run.paragraphIndex ?? 0;
    cell.set(paragraph, `${cell.get(paragraph) ?? ''}${run.text}`);
  }
  return {
    rows: size.rows,
    cols: size.cols,
    cells: cells.map((row) => row.map((cell) => [...cell.entries()].sort((a, b) => a[0] - b[0]).map(([, text]) => text).join('\n'))),
  };
}

function paragraphsForShape(
  shape: { readonly shapeId: string; readonly paragraphCount: number; readonly text: string },
  runMap: ReadonlyMap<number, readonly string[]> | undefined,
): readonly SlideParagraph[] {
  if (runMap !== undefined && runMap.size > 0) {
    const indexes = [...runMap.keys()];
    const maxIndex = Math.max(shape.paragraphCount - 1, ...indexes);
    const out: SlideParagraph[] = [];
    for (let index = 0; index <= maxIndex; index += 1) {
      const runs = runMap.get(index) ?? [];
      out.push({ text: runs.join(''), runs });
    }
    return out;
  }
  if (shape.text === '') return shape.paragraphCount > 0 ? [{ text: '', runs: [] }] : [];
  return shape.text.split('\n').map((text) => ({ text, runs: text === '' ? [] : [text] }));
}

export function buildSlidePreview(
  doc: OfficeDocument,
  slideIndex: number,
  size: { widthIn: number; heightIn: number } = { widthIn: DEFAULT_WIDTH_IN, heightIn: DEFAULT_HEIGHT_IN },
): SlidePreview {
  const shapes = doc.shapes(slideIndex);
  const runs = doc.runs(slideIndex);
  const runsByShape = new Map<string, Map<number, string[]>>();
  for (const run of runs) {
    if (run.shapeId === undefined || run.shapeId === '' || (run.cell !== null && run.cell !== undefined)) continue;
    let byParagraph = runsByShape.get(run.shapeId);
    if (byParagraph === undefined) {
      byParagraph = new Map<number, string[]>();
      runsByShape.set(run.shapeId, byParagraph);
    }
    const existing = byParagraph.get(run.paragraphIndex);
    if (existing === undefined) byParagraph.set(run.paragraphIndex, [run.text]);
    else existing.push(run.text);
  }

  const items: SlideItem[] = [];
  let withoutGeometry = 0;
  const unsupported = new Map<string, number>();
  const bump = (label: string): void => {
    unsupported.set(label, (unsupported.get(label) ?? 0) + 1);
  };

  for (const shape of shapes) {
    if (shape.geometry === null) {
      withoutGeometry += 1;
      continue;
    }
    const geometry = shape.geometry;
    const base = {
      shapeId: shape.shapeId,
      elementKind: shape.elementKind,
      name: shape.name,
      x: geometry.x / EMU_PER_INCH,
      y: geometry.y / EMU_PER_INCH,
      width: geometry.width / EMU_PER_INCH,
      height: geometry.height / EMU_PER_INCH,
      rotation: geometry.rotation,
      paragraphCount: shape.paragraphCount,
      placeholder: false,
    };
    if (shape.table !== null) {
      items.push({
        ...base,
        kind: 'table',
        text: shape.text,
        table: tableForRuns(runs, shape.shapeId, shape.table),
      });
      continue;
    }
    const paragraphs = paragraphsForShape(shape, runsByShape.get(shape.shapeId));
    if (shape.elementKind === 'picture') {
      bump('그림 이미지');
      items.push({ ...base, kind: 'picture', text: shape.text, paragraphs });
      continue;
    }
    if (shape.elementKind === 'graphicFrame') {
      bump('차트·SmartArt');
      items.push({ ...base, kind: 'chart', text: shape.text, paragraphs });
      continue;
    }
    if (shape.elementKind === 'connector') {
      items.push({ ...base, kind: 'connector', text: '', paragraphs });
      continue;
    }
    if (shape.elementKind === 'group') {
      bump('그룹 도형');
      items.push({ ...base, kind: 'group', text: shape.text, paragraphs });
      continue;
    }
    items.push({ ...base, kind: shape.text.trim() === '' ? 'shape' : 'text', text: shape.text, paragraphs });
  }

  return {
    widthIn: size.widthIn,
    heightIn: size.heightIn,
    items,
    unsupported: [...unsupported.entries()].map(([label, count]) => ({ label, count })),
    withoutGeometry,
  };
}

/* ── DOCX ─────────────────────────────────────────────────────────── */

export type DocxBlock =
  | {
      readonly kind: 'paragraph';
      readonly index: number;
      readonly text: string;
      /** 엔진 `docx.paragraph.list`의 `w:pStyle` styleId(없으면 null). */
      readonly style: string | null;
      /** 문단 안 런 경계(텍스트만; 서식은 계약 v1.2 읽기 표면 대기). */
      readonly runs: readonly string[];
      /** 엔진 본문 문단에 섹션 나눔(`w:sectPr`)이 있는가 — 분할·병합 거부 경계 안내용. */
      readonly hasSectionBreak?: boolean;
    }
  | { readonly kind: 'table'; readonly index: number; readonly table: PreviewTable };

export interface DocxPreview {
  readonly blocks: readonly DocxBlock[];
  readonly paragraphs: number;
  readonly tables: number;
  readonly unsupported: readonly { readonly label: string; readonly count: number }[];
}

export function buildDocxPreview(doc: OfficeDocument, groupIndex: number): DocxPreview {
  const runs = doc.runs(groupIndex);
  const paragraphs = new Map<
    number,
    { text: string; style: string | null; runs: string[]; hasSectionBreak: boolean }
  >();
  interface TableBuilder {
    rows: number;
    cols: number;
    cells: Array<Array<Map<number, string>>>;
  }
  const tables = new Map<number, TableBuilder>();

  // 본문(첫 구역)은 엔진의 본문 직계 문단 목록이 주소의 정본이다(R1.1 B2).
  // `runs()`의 paragraphIndex는 표 셀 문단까지 세므로 표 뒤 문단에서 어긋난다 — 그래서
  // 비표 런 그룹을 등장 순서대로 본문 문단 텍스트와 맞춰 잇는다.
  if (groupIndex === 0) {
    const body = doc.bodyParagraphs();
    const runGroups: string[][] = [];
    let currentRunParagraph: number | null = null;
    for (const run of runs) {
      if (run.cell !== null && run.cell !== undefined) continue;
      if (run.paragraphIndex !== currentRunParagraph) {
        runGroups.push([]);
        currentRunParagraph = run.paragraphIndex;
      }
      runGroups[runGroups.length - 1]?.push(run.text);
    }
    let cursor = 0;
    for (const paragraph of body) {
      let paragraphRuns: string[] = [];
      if (paragraph.text !== '') {
        let matched = -1;
        for (let index = cursor; index < runGroups.length; index += 1) {
          if ((runGroups[index] ?? []).join('') === paragraph.text) {
            matched = index;
            break;
          }
        }
        if (matched >= 0) {
          paragraphRuns = runGroups[matched] ?? [];
          cursor = matched + 1;
        } else {
          paragraphRuns = [paragraph.text];
        }
      }
      paragraphs.set(paragraph.index, {
        text: paragraph.text,
        style: paragraph.style,
        runs: paragraphRuns,
        hasSectionBreak: paragraph.hasSectionBreak,
      });
    }
  } else {
    for (const run of runs) {
      if (run.cell !== null && run.cell !== undefined) continue;
      const before = paragraphs.get(run.paragraphIndex);
      paragraphs.set(run.paragraphIndex, {
        text: `${before?.text ?? ''}${run.text}`,
        style: before?.style ?? null,
        runs: [...(before?.runs ?? []), run.text],
        hasSectionBreak: before?.hasSectionBreak ?? false,
      });
    }
  }

  for (const run of runs) {
    if (run.cell === null || run.cell === undefined) continue;
    let table = tables.get(run.cell.table);
    if (table === undefined) {
      table = { rows: 0, cols: 0, cells: [] };
      tables.set(run.cell.table, table);
    }
    while (table.cells.length <= run.cell.row) {
      table.cells.push(Array.from({ length: Math.max(table.cols, run.cell.col + 1) }, () => new Map<number, string>()));
    }
    const row = table.cells[run.cell.row] as Array<Map<number, string>>;
    while (row.length <= run.cell.col) row.push(new Map<number, string>());
    for (const tableRow of table.cells) {
      while (tableRow.length <= run.cell.col) tableRow.push(new Map<number, string>());
    }
    const cell = row[run.cell.col] as Map<number, string>;
    const paragraph = run.paragraphIndex;
    cell.set(paragraph, `${cell.get(paragraph) ?? ''}${run.text}`);
    table.rows = Math.max(table.rows, run.cell.row + 1);
    table.cols = Math.max(table.cols, run.cell.col + 1);
  }

  const blocks: DocxBlock[] = [];
  for (const [index, entry] of [...paragraphs.entries()].sort((a, b) => a[0] - b[0])) {
    blocks.push({
      kind: 'paragraph',
      index,
      text: entry.text,
      style: entry.style,
      runs: entry.runs,
      ...(entry.hasSectionBreak ? { hasSectionBreak: true } : {}),
    });
  }
  for (const [index, table] of [...tables.entries()].sort((a, b) => a[0] - b[0])) {
    blocks.push({
      kind: 'table',
      index,
      table: {
        rows: table.rows,
        cols: table.cols,
        cells: table.cells.map((row) =>
          Array.from({ length: table.cols }, (_, column) =>
            [...(row[column]?.entries() ?? [])]
              .sort((a, b) => a[0] - b[0])
              .map(([, text]) => text)
              .join('\n'),
          ),
        ),
      },
    });
  }

  const unsupported: { label: string; count: number }[] = [];
  const images = doc.inventory.parts.filter((part) => part.partName.startsWith('word/media/')).length;
  if (images > 0) unsupported.push({ label: '그림(본문 배치 미리보기)', count: images });
  const footnotes = doc.inventory.parts.filter((part) => /word\/(footnotes|endnotes)\.xml$/.test(part.partName)).length;
  if (footnotes > 0) unsupported.push({ label: '각주·미주', count: footnotes });
  const fields = doc.inventory.parts.filter((part) => /word\/comments\.xml$/.test(part.partName)).length;
  if (fields > 0) unsupported.push({ label: '메모', count: fields });

  return { blocks, paragraphs: paragraphs.size, tables: tables.size, unsupported };
}
