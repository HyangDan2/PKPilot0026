/**
 * PPTX 도형(Shape) 인벤토리 스캐너 — WO-0001A A105.
 *
 * 슬라이드 XML을 **다시 직렬화하지 않고** 요소 오프셋과 함께 읽는다. 그래야 인벤토리가
 * 말하는 위치·크기·텍스트가 실제 파트 바이트와 같은 원천을 갖고, 이후 편집(런 치환)도
 * 같은 오프셋 규칙을 쓴다.
 *
 * 읽는 것:
 *  - 요소 종류: `p:sp`(도형) · `p:pic`(그림) · `p:graphicFrame`(표/차트/OLE) ·
 *    `p:cxnSp`(연결선) · `p:grpSp`(그룹)
 *  - `p:cNvPr@id/@name/@descr` — 저자 부여 id. 주소 지정의 기준(`shapeId`)
 *  - `a:xfrm`의 `a:off@x,y` · `a:ext@cx,cy`(EMU) · `@rot` · `@flipH/@flipV`
 *  - `p:ph@type/@idx` — 레이아웃 placeholder 상속
 *  - `p:txBody`의 문단·런 수와 텍스트
 *  - `a:tbl`의 행/열 수, `a:graphicData@uri`, `a:blip@r:embed`
 *  - 그룹 중첩(`depth`, `parentShapeId`)
 *
 * 주의: 파일명으로 슬라이드를 추측하지 않는다. 이 모듈은 파트 하나의 XML만 본다.
 */

import { iterTags } from './xml.js';

export type ShapeElementKind = 'shape' | 'picture' | 'graphicFrame' | 'connector' | 'group';

export interface ShapeGeometry {
  /** `a:off@x` (EMU) */ x: number;
  /** `a:off@y` (EMU) */ y: number;
  /** `a:ext@cx` (EMU) */ cx: number;
  /** `a:ext@cy` (EMU) */ cy: number;
  /** `a:xfrm@rot` (1/60000도). 없으면 0. */ rotation: number;
  flipH: boolean;
  flipV: boolean;
}

export interface ShapeTableInfo {
  rows: number;
  cols: number;
}

export interface ShapeRecord {
  partName: string;
  /** 파트 안에서 0부터 시작하는 등장 순서. */
  index: number;
  elementKind: ShapeElementKind;
  /** `p:cNvPr@id`. 없으면 `null`(주소 지정 불가). */
  shapeId: string | null;
  name: string | null;
  description: string | null;
  placeholderType: string | null;
  placeholderIndex: string | null;
  geometry: ShapeGeometry | null;
  /** 문단 텍스트를 `\n`으로 이은 값. */
  text: string;
  paragraphCount: number;
  runCount: number;
  table: ShapeTableInfo | null;
  /** `a:graphicData@uri` (표·차트·다이어그램 등). */
  graphicUri: string | null;
  /** `a:blip@r:embed` — 그림 파트 관계 id. */
  embedId: string | null;
  /** 그룹 중첩 깊이(최상위 0). */
  depth: number;
  parentShapeId: string | null;
  /** 여는 태그 시작 오프셋. */ start: number;
  /** 닫는 태그 끝 오프셋. */ end: number;
}

const SHAPE_ELEMENTS: Readonly<Record<string, ShapeElementKind>> = {
  'p:sp': 'shape',
  'p:pic': 'picture',
  'p:graphicFrame': 'graphicFrame',
  'p:cxnSp': 'connector',
  'p:grpSp': 'group',
};

interface Builder {
  record: ShapeRecord;
  paragraphs: string[][];
  firstTransformSeen: boolean;
  firstRow: { cols: number } | null;
}

/** 슬라이드 XML 하나에서 도형 인벤토리를 만든다. */
export function scanPptxShapes(xml: string, partName: string): ShapeRecord[] {
  const out: ShapeRecord[] = [];
  const stack: Builder[] = [];

  for (const tag of iterTags(xml)) {
    if (tag.isClose) {
      const kind = SHAPE_ELEMENTS[tag.name];
      if (kind) {
        const builder = stack.pop();
        if (builder) {
          builder.record.end = tag.end;
          finalize(builder);
        }
      }
      continue;
    }

    const kind = SHAPE_ELEMENTS[tag.name];
    if (kind) {
      const parent = stack[stack.length - 1];
      const record: ShapeRecord = {
        partName,
        index: out.length,
        elementKind: kind,
        shapeId: null,
        name: null,
        description: null,
        placeholderType: null,
        placeholderIndex: null,
        geometry: null,
        text: '',
        paragraphCount: 0,
        runCount: 0,
        table: null,
        graphicUri: null,
        embedId: null,
        depth: stack.length,
        parentShapeId: parent?.record.shapeId ?? null,
        start: tag.start,
        end: tag.end,
      };
      if (tag.isSelfClose) {
        out.push(record);
        continue;
      }
      out.push(record);
      stack.push({ record, paragraphs: [], firstTransformSeen: false, firstRow: null });
      continue;
    }

    const builder = stack[stack.length - 1];
    if (!builder) continue;
    const record = builder.record;

    if (tag.name === 'p:cNvPr') {
      if (record.shapeId === null && tag.attrs['id'] !== undefined) record.shapeId = tag.attrs['id'];
      if (record.name === null && tag.attrs['name'] !== undefined) record.name = tag.attrs['name'];
      if (record.description === null && tag.attrs['descr'] !== undefined) {
        record.description = tag.attrs['descr'];
      }
      continue;
    }

    if (tag.name === 'p:ph') {
      record.placeholderType = tag.attrs['type'] ?? 'body';
      record.placeholderIndex = tag.attrs['idx'] ?? null;
      continue;
    }

    if ((tag.name === 'a:xfrm' || tag.name === 'p:xfrm') && !builder.firstTransformSeen) {
      // 그룹의 자식 변환(`a:chOff`/`a:chExt`)과 충돌하지 않도록 첫 xfrm만 쓴다.
      builder.firstTransformSeen = true;
      record.geometry = {
        x: 0,
        y: 0,
        cx: 0,
        cy: 0,
        rotation: Number(tag.attrs['rot'] ?? 0) / 60000,
        flipH: tag.attrs['flipH'] === '1' || tag.attrs['flipH'] === 'true',
        flipV: tag.attrs['flipV'] === '1' || tag.attrs['flipV'] === 'true',
      };
      continue;
    }

    if ((tag.name === 'a:off' || tag.name === 'a:ext') && record.geometry) {
      const x = tag.attrs['x'];
      const y = tag.attrs['y'];
      const cx = tag.attrs['cx'];
      const cy = tag.attrs['cy'];
      if (tag.name === 'a:off') {
        if (x !== undefined) record.geometry.x = Number(x);
        if (y !== undefined) record.geometry.y = Number(y);
      } else {
        if (cx !== undefined) record.geometry.cx = Number(cx);
        if (cy !== undefined) record.geometry.cy = Number(cy);
      }
      continue;
    }

    if (tag.name === 'a:p') {
      record.paragraphCount += 1;
      builder.paragraphs.push([]);
      continue;
    }

    if (tag.name === 'a:r' || tag.name === 'a:fld') {
      record.runCount += 1;
      continue;
    }

    if (tag.name === 'a:t') {
      const content = tag.isSelfClose ? '' : readInnerText(xml, tag.end, '</a:t>');
      if (content !== null) {
        const paragraph = builder.paragraphs[builder.paragraphs.length - 1];
        if (paragraph) paragraph.push(content);
      }
      continue;
    }

    if (tag.name === 'a:tbl') {
      record.table = { rows: 0, cols: 0 };
      continue;
    }

    if (tag.name === 'a:tr') {
      if (record.table) record.table.rows += 1;
      if (builder.firstRow === null) builder.firstRow = { cols: 0 };
      continue;
    }

    if (tag.name === 'a:tc') {
      const firstRow = builder.firstRow;
      if (firstRow && record.table && record.table.rows <= 1) {
        firstRow.cols += 1;
        record.table.cols = firstRow.cols;
      }
      continue;
    }

    if (tag.name === 'a:graphicData') {
      record.graphicUri = tag.attrs['uri'] ?? record.graphicUri;
      continue;
    }

    if (tag.name === 'a:blip') {
      record.embedId = tag.attrs['r:embed'] ?? record.embedId;
    }
  }

  return out;
}

function finalize(builder: Builder): void {
  builder.record.text = builder.paragraphs.map((parts) => parts.join('')).join('\n');
}

function readInnerText(xml: string, from: number, close: string): string | null {
  const closeAt = xml.indexOf(close, from);
  if (closeAt < 0) return null;
  return decodeInline(xml.slice(from, closeAt));
}

function decodeInline(value: string): string {
  return value
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

/** 저자 부여 id로 도형을 찾는다. 같은 id가 여럿이면 전부 돌려준다. */
export function findShapesById(records: readonly ShapeRecord[], shapeId: string): ShapeRecord[] {
  return records.filter((record) => record.shapeId === shapeId);
}

/** 슬라이드의 모든 도형을 깊이 우선 순서로(그룹 포함) 돌려준다. */
export function flattenShapes(records: readonly ShapeRecord[]): ShapeRecord[] {
  return [...records].sort((a, b) => a.start - b.start);
}
