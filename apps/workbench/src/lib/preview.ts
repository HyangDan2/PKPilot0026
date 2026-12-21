/**
 * 미리보기 모델 — B305(PPTX)·B306(XLSX 보조)·B307(DOCX).
 *
 * 엔진은 "객체·런"을 주지만 화면이 필요로 하는 것은 **배치된 페이지**다. 이 모듈은
 * 슬라이드 도형을 인치 좌표로, DOCX 런을 문단·표 블록으로 옮긴다. 표현할 수 없는
 * 요소(그림 바이트·차트·SmartArt 등)는 숨기지 않고 `unsupported`로 **명시**한다.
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

export type SlideItemKind = 'text' | 'table' | 'picture' | 'chart' | 'connector' | 'group' | 'shape';

export interface SlideItem {
  readonly shapeId: string;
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

function tableForRuns(
  runs: readonly { readonly shapeId?: string; readonly cell?: { readonly table: number; readonly row: number; readonly col: number } | null; readonly text: string }[],
  shapeId: string,
  size: { rows: number; cols: number },
): PreviewTable {
  const grid: string[][] = Array.from({ length: size.rows }, () => Array.from({ length: size.cols }, () => ''));
  for (const run of runs) {
    if (run.shapeId !== shapeId || run.cell === null || run.cell === undefined) continue;
    const row = grid[run.cell.row];
    if (row === undefined) continue;
    row[run.cell.col] = (row[run.cell.col] ?? '') + run.text;
  }
  return { rows: size.rows, cols: size.cols, cells: grid };
}

export function buildSlidePreview(
  doc: OfficeDocument,
  slideIndex: number,
  size: { widthIn: number; heightIn: number } = { widthIn: DEFAULT_WIDTH_IN, heightIn: DEFAULT_HEIGHT_IN },
): SlidePreview {
  const shapes = doc.shapes(slideIndex);
  const runs = doc.runs(slideIndex);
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
    if (shape.elementKind === 'picture') {
      bump('그림 이미지');
      items.push({ ...base, kind: 'picture', text: shape.text });
      continue;
    }
    if (shape.elementKind === 'graphicFrame') {
      bump('차트·SmartArt');
      items.push({ ...base, kind: 'chart', text: shape.text });
      continue;
    }
    if (shape.elementKind === 'connector') {
      items.push({ ...base, kind: 'connector', text: '' });
      continue;
    }
    if (shape.elementKind === 'group') {
      bump('그룹 도형');
      items.push({ ...base, kind: 'group', text: shape.text });
      continue;
    }
    items.push({ ...base, kind: shape.text.trim() === '' ? 'shape' : 'text', text: shape.text });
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
  const paragraphs = new Map<number, { text: string; hasSectionBreak: boolean }>();
  const tables = new Map<number, { rows: number; cols: number; cells: string[][] }>();

  // 본문(첫 구역)은 엔진의 본문 직계 문단 목록이 주소의 정본이다(R1.1 B2).
  // `runs()`의 paragraphIndex는 표 셀 문단까지 세므로 표 뒤 문단에서 어긋난다.
  if (groupIndex === 0) {
    for (const paragraph of doc.bodyParagraphs()) {
      paragraphs.set(paragraph.index, { text: paragraph.text, hasSectionBreak: paragraph.hasSectionBreak });
    }
  }

  for (const run of runs) {
    if (run.cell === null || run.cell === undefined) {
      if (groupIndex !== 0) {
        const before = paragraphs.get(run.paragraphIndex);
        paragraphs.set(run.paragraphIndex, {
          text: `${before?.text ?? ''}${run.text}`,
          hasSectionBreak: before?.hasSectionBreak ?? false,
        });
      }
      continue;
    }
    const table = tables.get(run.cell.table) ?? { rows: 0, cols: 0, cells: [] };
    while (table.cells.length <= run.cell.row) table.cells.push([]);
    const row = table.cells[run.cell.row] as string[];
    while (row.length <= run.cell.col) row.push('');
    row[run.cell.col] = `${row[run.cell.col] ?? ''}${run.text}`;
    table.rows = Math.max(table.rows, run.cell.row + 1);
    table.cols = Math.max(table.cols, run.cell.col + 1);
    tables.set(run.cell.table, table);
  }

  const blocks: DocxBlock[] = [];
  for (const [index, entry] of [...paragraphs.entries()].sort((a, b) => a[0] - b[0])) {
    blocks.push({
      kind: 'paragraph',
      index,
      text: entry.text,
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
        cells: table.cells.map((row) => Array.from({ length: table.cols }, (_, column) => row[column] ?? '')),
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
