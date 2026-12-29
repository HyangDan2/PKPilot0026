import { randomUUID } from 'node:crypto';

import type { DocumentSession } from '@pkpilot0026/contracts';
import { DocxDocument } from '@pkpilot0026/docx';
import { normalizeCoreProperties } from '@pkpilot0026/docx/create';
import {
  decodeEntities,
  OoxmlPackage,
  partText,
  readRasterMediaPart,
  unzipMap,
} from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';
import { createWorkbook, writeXlsxBrowser, type Cell, type Workbook } from '@pkpilot0026/xlsx';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';
import {
  Document,
  HeadingLevel,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import PptxGenJS from 'pptxgenjs';

import { OfficeModuleError } from './errors.js';

export type ArtifactKind = 'docx' | 'xlsx' | 'pptx';
export type ArtifactRole = 'source' | 'target' | 'output';

export const DEFAULT_ARTIFACT_TTL_MS = 2 * 60 * 60 * 1000; // 2 hours
export const MAX_ARTIFACT_UPLOAD_BYTES = 30 * 1024 * 1024; // 30 MB

export interface ArtifactRecord {
  readonly artifactId: string;
  readonly sessionId: string;
  readonly name: string;
  readonly kind: ArtifactKind;
  role: ArtifactRole;
  revision: number;
  sizeBytes: number;
  updatedAt: string;
  bytes: Uint8Array;
}

export type ArtifactMetadata = Omit<ArtifactRecord, 'bytes'>;

export interface ArtifactStoreOptions {
  readonly ttlMs?: number;
  readonly cleanupIntervalMs?: number;
}

export interface ReadArtifactOptions {
  readonly mode?: 'summary' | 'content';
  readonly sheet?: string;
  readonly range?: string;
  readonly find?: string;
  readonly offset?: number;
  readonly limit?: number;
  readonly slideIndex?: number;
}

export interface ArtifactOperation {
  readonly functionId: string;
  readonly request: Record<string, unknown>;
}

export interface CreateArtifactInput {
  readonly sessionId: string;
  readonly format: ArtifactKind;
  readonly filename: string;
  readonly role?: 'output' | 'target';
  readonly title?: string;
  readonly content?: Record<string, unknown>;
  readonly ops?: readonly ArtifactOperation[];
}

export interface ApplyArtifactChangesInput {
  readonly sessionId: string;
  readonly artifactId: string;
  readonly expectedRevision?: number;
  readonly ops: readonly ArtifactOperation[];
}

export interface CopyArtifactMediaInput {
  readonly sessionId: string;
  readonly sourceArtifactId: string;
  readonly targetArtifactId: string;
  readonly sourcePartName?: string;
  readonly targetHint?: Record<string, unknown>;
}

interface SessionBucket {
  readonly artifacts: Map<string, ArtifactRecord>;
  lastAccessedAt: number;
}

type CellPrimitive = string | number | boolean | null;

function toMetadata(record: ArtifactRecord): ArtifactMetadata {
  return {
    artifactId: record.artifactId,
    sessionId: record.sessionId,
    name: record.name,
    kind: record.kind,
    role: record.role,
    revision: record.revision,
    sizeBytes: record.sizeBytes,
    updatedAt: record.updatedAt,
  };
}

export function inferArtifactKind(filename: string): ArtifactKind {
  const lower = filename.trim().toLowerCase();
  if (lower.endsWith('.docx')) return 'docx';
  if (lower.endsWith('.xlsx')) return 'xlsx';
  if (lower.endsWith('.pptx')) return 'pptx';
  throw new OfficeModuleError(
    'INVALID_REQUEST',
    `Unsupported artifact extension for "${filename}". Expected .docx, .xlsx, or .pptx.`,
  );
}

function validateRole(role: unknown): ArtifactRole {
  if (role === 'source' || role === 'target' || role === 'output') {
    return role;
  }
  throw new OfficeModuleError(
    'INVALID_REQUEST',
    `Invalid artifact role "${String(role)}". Expected source, target, or output.`,
  );
}

function openEngineSession(kind: ArtifactKind, bytes: Uint8Array): DocumentSession {
  switch (kind) {
    case 'docx':
      return DocxDocument.open(bytes);
    case 'xlsx':
      return XlsxDocument.open(bytes);
    case 'pptx':
      return PptxDocument.open(bytes);
  }
}

async function executeEngineOps(
  kind: ArtifactKind,
  bytes: Uint8Array,
  ops: readonly ArtifactOperation[],
): Promise<{ bytes: Uint8Array; results: Array<{ functionId: string; ok: boolean; data?: unknown }> }> {
  const session = openEngineSession(kind, bytes);
  const results: Array<{ functionId: string; ok: boolean; data?: unknown }> = [];

  for (const op of ops) {
    const res = await session.execute({
      functionId: op.functionId,
      request: op.request,
    });
    if (!res.ok) {
      throw new OfficeModuleError(
        'INVALID_REQUEST',
        `Operation "${op.functionId}" failed: ${res.error?.message ?? 'unknown error'}`,
        { details: { functionId: op.functionId, error: res.error } },
      );
    }
    results.push({ functionId: op.functionId, ok: true, data: res.value });
  }

  const saved = await session.export();
  return { bytes: saved, results };
}

/* -------------------------------------------------------------------------- */
/* Fast Native OOXML Readers                                                  */
/* -------------------------------------------------------------------------- */

const MEDIA_PART_RE = /^(xl|word|ppt)\/media\/.+/;
const TOTAL_ROW_RE = /^(합계|총계|소계|total|subtotal|grand\s*total)\b|합계|총계|소계/i;

function collectMediaParts(parts: Map<string, Uint8Array>): string[] {
  const media: string[] = [];
  for (const name of parts.keys()) {
    if (MEDIA_PART_RE.test(name)) {
      media.push(name);
    }
  }
  media.sort();
  return media;
}

function colIndexToLetters(colIdx: number): string {
  let n = colIdx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function colLettersToIndex(letters: string): number {
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return col - 1;
}

function parseCellRef(ref: string): { col: number; row: number } | null {
  let split = 0;
  while (split < ref.length && ref.charCodeAt(split) >= 65) {
    split++;
  }
  if (split === 0 || split === ref.length) return null;
  const col = colLettersToIndex(ref.slice(0, split).toUpperCase());
  const row = Number(ref.slice(split));
  if (!Number.isInteger(col) || col < 0 || !Number.isInteger(row) || row < 1) return null;
  return { col, row };
}

function parseRangeSpec(rangeStr: string): {
  sheet?: string;
  startCol: number;
  startRow: number;
  endCol: number;
  endRow: number;
} | null {
  let sheet: string | undefined;
  let addr = rangeStr.trim();
  const bang = addr.indexOf('!');
  if (bang >= 0) {
    sheet = addr.slice(0, bang).replace(/^'|'$/g, '');
    addr = addr.slice(bang + 1);
  }
  const colon = addr.indexOf(':');
  const startStr = (colon >= 0 ? addr.slice(0, colon) : addr).replace(/\$/g, '');
  const endStr = (colon >= 0 ? addr.slice(colon + 1) : addr).replace(/\$/g, '');
  const start = parseCellRef(startStr);
  const end = parseCellRef(endStr);
  if (!start || !end) return null;
  return {
    ...(sheet ? { sheet } : {}),
    startCol: Math.min(start.col, end.col),
    startRow: Math.min(start.row, end.row),
    endCol: Math.max(start.col, end.col),
    endRow: Math.max(start.row, end.row),
  };
}

function extractAttr(tag: string, attrName: string): string | undefined {
  // Fast attribute lookup without backtracking
  const dq = `${attrName}="`;
  let idx = tag.indexOf(dq);
  if (idx >= 0 && (idx === 0 || tag.charCodeAt(idx - 1) <= 32)) {
    const start = idx + dq.length;
    const end = tag.indexOf('"', start);
    if (end >= 0) return tag.slice(start, end);
  }
  const sq = `${attrName}='`;
  idx = tag.indexOf(sq);
  if (idx >= 0 && (idx === 0 || tag.charCodeAt(idx - 1) <= 32)) {
    const start = idx + sq.length;
    const end = tag.indexOf("'", start);
    if (end >= 0) return tag.slice(start, end);
  }
  return undefined;
}

function extractAllTextTags(xmlSlice: string, tagName: string): string {
  const openPrefix = `<${tagName}`;
  const closeTag = `</${tagName}>`;
  let pos = 0;
  let result = '';
  while (true) {
    const start = xmlSlice.indexOf(openPrefix, pos);
    if (start < 0) break;
    const nextChar = xmlSlice.charCodeAt(start + openPrefix.length);
    if (nextChar !== 62 && nextChar > 32 && nextChar !== 47) {
      pos = start + openPrefix.length;
      continue;
    }
    const gt = xmlSlice.indexOf('>', start);
    if (gt < 0) break;
    if (xmlSlice.charCodeAt(gt - 1) === 47) {
      pos = gt + 1;
      continue;
    }
    const end = xmlSlice.indexOf(closeTag, gt + 1);
    if (end < 0) break;
    result += decodeEntities(xmlSlice.slice(gt + 1, end));
    pos = end + closeTag.length;
  }
  return result;
}

function parseSharedStringsFast(xml: string): string[] {
  const strings: string[] = [];
  let pos = 0;
  while (true) {
    const siStart = xml.indexOf('<si', pos);
    if (siStart < 0) break;
    const nextChar = xml.charCodeAt(siStart + 3);
    if (nextChar !== 62 && nextChar > 32) {
      pos = siStart + 3;
      continue;
    }
    const gt = xml.indexOf('>', siStart);
    if (gt < 0) break;
    if (xml.charCodeAt(gt - 1) === 47) {
      strings.push('');
      pos = gt + 1;
      continue;
    }
    const siEnd = xml.indexOf('</si>', gt + 1);
    if (siEnd < 0) break;
    strings.push(extractAllTextTags(xml.slice(gt + 1, siEnd), 't'));
    pos = siEnd + 5;
  }
  return strings;
}

interface XlsxSheetInfo {
  readonly name: string;
  readonly partPath: string;
}

function resolveWorkbookSheets(parts: Map<string, Uint8Array>): XlsxSheetInfo[] {
  const wbBytes = parts.get('xl/workbook.xml');
  const relsBytes = parts.get('xl/_rels/workbook.xml.rels');

  if (wbBytes && relsBytes) {
    const relMap = new Map<string, string>();
    const relsXml = partText(relsBytes);
    let rPos = 0;
    while (true) {
      const idx = relsXml.indexOf('<Relationship', rPos);
      if (idx < 0) break;
      const gt = relsXml.indexOf('>', idx);
      if (gt < 0) break;
      const tag = relsXml.slice(idx, gt + 1);
      const id = extractAttr(tag, 'Id');
      const target = extractAttr(tag, 'Target');
      if (id && target) {
        const normalized = target.startsWith('/')
          ? target.slice(1)
          : target.startsWith('xl/')
            ? target
            : `xl/${target}`;
        relMap.set(id, normalized);
      }
      rPos = gt + 1;
    }

    const sheets: XlsxSheetInfo[] = [];
    const wbXml = partText(wbBytes);
    let sPos = 0;
    while (true) {
      const idx = wbXml.indexOf('<sheet', sPos);
      if (idx < 0) break;
      const nextChar = wbXml.charCodeAt(idx + 6);
      if (nextChar !== 62 && nextChar > 32) {
        sPos = idx + 6;
        continue;
      }
      const gt = wbXml.indexOf('>', idx);
      if (gt < 0) break;
      const tag = wbXml.slice(idx, gt + 1);
      const name = extractAttr(tag, 'name');
      const rId = extractAttr(tag, 'r:id') ?? extractAttr(tag, 'id');
      if (name && rId) {
        const partPath = relMap.get(rId);
        if (partPath && parts.has(partPath)) {
          sheets.push({ name: decodeEntities(name), partPath });
        }
      }
      sPos = gt + 1;
    }
    if (sheets.length > 0) return sheets;
  }

  const fallback: XlsxSheetInfo[] = [];
  for (const name of parts.keys()) {
    const match = /^xl\/worksheets\/sheet(\d+)\.xml$/i.exec(name);
    if (match) {
      fallback.push({ name: `Sheet${match[1]}`, partPath: name });
    }
  }
  fallback.sort((a, b) => a.partPath.localeCompare(b.partPath, undefined, { numeric: true }));
  return fallback;
}

function scanWorksheetRows(
  xml: string,
  sharedStrings: string[],
  onRow: (rowNum: number, cells: CellPrimitive[]) => boolean | void,
): void {
  let pos = 0;
  let autoRow = 0;

  while (true) {
    const rowStart = xml.indexOf('<row', pos);
    if (rowStart < 0) break;
    const nextChar = xml.charCodeAt(rowStart + 4);
    if (nextChar !== 62 && nextChar > 32 && nextChar !== 47) {
      pos = rowStart + 4;
      continue;
    }
    const rowGt = xml.indexOf('>', rowStart);
    if (rowGt < 0) break;
    const rowTag = xml.slice(rowStart, rowGt + 1);
    const rAttr = extractAttr(rowTag, 'r');
    const rowNum = rAttr ? Number(rAttr) : autoRow + 1;
    autoRow = rowNum;

    if (xml.charCodeAt(rowGt - 1) === 47) {
      pos = rowGt + 1;
      continue;
    }

    const rowEnd = xml.indexOf('</row>', rowGt + 1);
    if (rowEnd < 0) break;

    const cells: CellPrimitive[] = [];
    let cPos = rowGt + 1;
    let autoCol = 0;

    while (cPos < rowEnd) {
      const cStart = xml.indexOf('<c', cPos);
      if (cStart < 0 || cStart >= rowEnd) break;
      const cNext = xml.charCodeAt(cStart + 2);
      if (cNext !== 62 && cNext > 32 && cNext !== 47) {
        cPos = cStart + 2;
        continue;
      }
      const cGt = xml.indexOf('>', cStart);
      if (cGt < 0 || cGt >= rowEnd) break;
      const cTag = xml.slice(cStart, cGt + 1);

      let colIdx = autoCol;
      const cellRef = extractAttr(cTag, 'r');
      if (cellRef) {
        const parsed = parseCellRef(cellRef);
        if (parsed) colIdx = parsed.col;
      }
      autoCol = colIdx + 1;

      if (xml.charCodeAt(cGt - 1) === 47) {
        cPos = cGt + 1;
        continue;
      }

      const cEnd = xml.indexOf('</c>', cGt + 1);
      if (cEnd < 0 || cEnd > rowEnd) break;

      const tAttr = extractAttr(cTag, 't') ?? 'n';
      const inner = xml.slice(cGt + 1, cEnd);
      let val: CellPrimitive = null;

      if (tAttr === 'inlineStr') {
        val = extractAllTextTags(inner, 't');
      } else {
        const vStart = inner.indexOf('<v');
        if (vStart >= 0) {
          const vGt = inner.indexOf('>', vStart);
          const vEnd = inner.indexOf('</v>', vGt + 1);
          if (vGt >= 0 && vEnd >= 0) {
            const rawVal = inner.slice(vGt + 1, vEnd);
            if (tAttr === 's') {
              const sIdx = Number(rawVal);
              val = sharedStrings[sIdx] ?? '';
            } else if (tAttr === 'b') {
              val = rawVal === '1' || rawVal === 'true';
            } else if (tAttr === 'str' || tAttr === 'e') {
              val = decodeEntities(rawVal);
            } else {
              const num = Number(rawVal);
              val = Number.isFinite(num) && rawVal !== '' ? num : decodeEntities(rawVal);
            }
          }
        }
      }

      while (cells.length < colIdx) {
        cells.push(null);
      }
      cells[colIdx] = val;
      cPos = cEnd + 4;
    }

    const shouldContinue = onRow(rowNum, cells);
    if (shouldContinue === false) break;
    pos = rowEnd + 6;
  }
}

function truncateCellForSummary(val: CellPrimitive): CellPrimitive {
  if (typeof val === 'string' && val.length > 60) {
    return `${val.slice(0, 57)}...`;
  }
  return val;
}

function readXlsxArtifact(
  parts: Map<string, Uint8Array>,
  options: ReadArtifactOptions,
): Record<string, unknown> {
  const mode = options.mode ?? 'summary';
  const sheets = resolveWorkbookSheets(parts);
  const ssBytes = parts.get('xl/sharedStrings.xml');
  const sharedStrings = ssBytes ? parseSharedStringsFast(partText(ssBytes)) : [];
  const mediaParts = collectMediaParts(parts);

  if (mode === 'summary') {
    const sheetSummaries: Array<Record<string, unknown>> = [];
    for (const sheet of sheets) {
      const sheetBytes = parts.get(sheet.partPath);
      if (!sheetBytes) continue;
      const xml = partText(sheetBytes);

      let rowCount = 0;
      let colCount = 0;
      let headers: CellPrimitive[] = [];
      const sampleRows: Array<{ row: number; values: CellPrimitive[] }> = [];
      const lastRows: Array<{ row: number; values: CellPrimitive[] }> = [];
      const totalRows: Array<{ row: number; values: CellPrimitive[] }> = [];
      const colStats = new Map<number, { count: number; sum: number; min: number; max: number }>();

      scanWorksheetRows(xml, sharedStrings, (rowNum, cells) => {
        rowCount++;
        if (cells.length > colCount) colCount = cells.length;

        const compactCells = cells.slice(0, 20).map(truncateCellForSummary);
        if (rowNum === 1 && headers.length === 0) {
          headers = cells.slice(0, 40).map(truncateCellForSummary);
        }

        if (sampleRows.length < 5) {
          sampleRows.push({ row: rowNum, values: compactCells });
        }
        lastRows.push({ row: rowNum, values: compactCells });
        if (lastRows.length > 3) lastRows.shift();

        if (rowNum >= 2) {
          const isTotalRow = cells.some(
            (c) => typeof c === 'string' && TOTAL_ROW_RE.test(c.trim()),
          );
          if (isTotalRow) {
            if (totalRows.length < 10) {
              totalRows.push({ row: rowNum, values: compactCells });
            }
          } else {
            const limitCols = Math.min(cells.length, 30);
            for (let c = 0; c < limitCols; c++) {
              const v = cells[c];
              if (typeof v === 'number' && Number.isFinite(v)) {
                let st = colStats.get(c);
                if (!st) {
                  st = { count: 0, sum: 0, min: v, max: v };
                  colStats.set(c, st);
                }
                st.count++;
                st.sum += v;
                if (v < st.min) st.min = v;
                if (v > st.max) st.max = v;
              }
            }
          }
        }
      });

      const numericColumns = [...colStats.entries()]
        .sort((a, b) => a[0] - b[0])
        .map(([colIdx, st]) => ({
          col: colIndexToLetters(colIdx),
          header: headers[colIdx] ?? '',
          count: st.count,
          sum: Number(st.sum.toFixed(6)),
          avg: Number((st.sum / st.count).toFixed(4)),
          min: st.min,
          max: st.max,
        }));

      sheetSummaries.push({
        name: sheet.name,
        rowCount,
        colCount,
        headers: headers.slice(0, 20),
        numericColumns,
        ...(totalRows.length > 0 ? { totalRows } : {}),
        sampleRows,
        lastRows,
      });
    }

    const summary: Record<string, unknown> = {
      kind: 'xlsx',
      mode: 'summary',
      sheetCount: sheets.length,
      sheets: sheetSummaries,
      mediaParts,
    };

    // Ensure compact summary (<6KB)
    if (JSON.stringify(summary).length > 5800) {
      for (const s of sheetSummaries) {
        s.lastRows = (s.lastRows as unknown[]).slice(-2);
        s.sampleRows = (s.sampleRows as unknown[]).slice(0, 3);
        s.numericColumns = (s.numericColumns as unknown[]).slice(0, 12);
      }
    }
    return summary;
  }

  // mode === 'content'
  const rangeParsed = options.range ? parseRangeSpec(options.range) : null;
  const targetSheetName = options.sheet ?? rangeParsed?.sheet;
  const targetSheet =
    (targetSheetName ? sheets.find((s) => s.name === targetSheetName) : sheets[0]) ?? sheets[0];
  if (!targetSheet) {
    throw new OfficeModuleError('DOCUMENT_NOT_FOUND', 'No worksheet found in XLSX artifact');
  }
  const sheetBytes = parts.get(targetSheet.partPath);
  if (!sheetBytes) {
    throw new OfficeModuleError('DOCUMENT_NOT_FOUND', `Worksheet part missing: ${targetSheet.partPath}`);
  }
  const xml = partText(sheetBytes);
  const offset = Math.max(0, options.offset ?? 0);
  const limit = Math.min(500, Math.max(1, options.limit ?? 50));
  const findLower = options.find ? options.find.toLowerCase() : null;

  const rows: Array<{ row: number; values: CellPrimitive[] }> = [];
  let matchedCount = 0;

  scanWorksheetRows(xml, sharedStrings, (rowNum, cells) => {
    if (rangeParsed) {
      if (rowNum < rangeParsed.startRow) return true;
      if (rowNum > rangeParsed.endRow) return false;
      const sliced = cells.slice(rangeParsed.startCol, rangeParsed.endCol + 1);
      if (findLower) {
        const hit = sliced.some((c) => c !== null && String(c).toLowerCase().includes(findLower));
        if (!hit) return true;
      }
      if (matchedCount >= offset && rows.length < limit) {
        rows.push({ row: rowNum, values: sliced });
      }
      matchedCount++;
      return rows.length < limit;
    }

    if (findLower) {
      const hit = cells.some((c) => c !== null && String(c).toLowerCase().includes(findLower));
      if (!hit) return true;
      if (matchedCount >= offset && rows.length < limit) {
        rows.push({ row: rowNum, values: cells });
      }
      matchedCount++;
      return rows.length < limit;
    }

    if (matchedCount >= offset && rows.length < limit) {
      rows.push({ row: rowNum, values: cells });
    }
    matchedCount++;
    return rows.length < limit;
  });

  return {
    kind: 'xlsx',
    mode: 'content',
    sheet: targetSheet.name,
    offset,
    limit,
    returnedRows: rows.length,
    rows,
  };
}

/* --- DOCX Fast Reader --- */

const NUMBERED_HEADING_RE = /^(?:\d+\.(?:\d+\.)*|제\s*\d+\s*[장절조항]|(?:Chapter|Section)\s+\d+\s*[.:–—-])\s*\S/i;
const KPI_LINE_RE = /\d[\d,.]*\s*(?:%|원|억|만|건|명|개|\$|€|₩|USD|KRW)|\b\d{1,3}(?:,\d{3})+\b/i;

function extractDocxParagraphText(pXml: string): {
  text: string;
  headingLevel: number | null;
  pageBreaks: number;
} {
  let headingLevel: number | null = null;
  const pStyleIdx = pXml.indexOf('<w:pStyle');
  if (pStyleIdx >= 0) {
    const gt = pXml.indexOf('>', pStyleIdx);
    if (gt >= 0) {
      const styleVal = extractAttr(pXml.slice(pStyleIdx, gt + 1), 'w:val') ?? '';
      const hm = /^(?:Heading|제목\s*)([1-6])$/i.exec(styleVal.trim()) ?? /^([1-3])$/.exec(styleVal.trim());
      if (hm) {
        headingLevel = Number(hm[1]);
      }
    }
  }

  let pageBreaks = 0;
  let brPos = 0;
  while (true) {
    const brIdx = pXml.indexOf('<w:br', brPos);
    if (brIdx < 0) break;
    const gt = pXml.indexOf('>', brIdx);
    if (gt < 0) break;
    if (extractAttr(pXml.slice(brIdx, gt + 1), 'w:type') === 'page') {
      pageBreaks++;
    }
    brPos = gt + 1;
  }

  const text = extractAllTextTags(pXml, 'w:t').trim();
  if (headingLevel === null && text.length > 0 && text.length <= 120 && NUMBERED_HEADING_RE.test(text)) {
    headingLevel = 1;
  }

  return { text, headingLevel, pageBreaks };
}

function extractDocxTableRows(tblXml: string): string[][] {
  const rows: string[][] = [];
  let rPos = 0;
  while (true) {
    const trStart = tblXml.indexOf('<w:tr', rPos);
    if (trStart < 0) break;
    const nextChar = tblXml.charCodeAt(trStart + 5);
    if (nextChar !== 62 && nextChar > 32) {
      rPos = trStart + 5;
      continue;
    }
    const trEnd = tblXml.indexOf('</w:tr>', trStart);
    if (trEnd < 0) break;
    const rowXml = tblXml.slice(trStart, trEnd);

    const cells: string[] = [];
    let cPos = 0;
    while (true) {
      const tcStart = rowXml.indexOf('<w:tc', cPos);
      if (tcStart < 0) break;
      const tcNext = rowXml.charCodeAt(tcStart + 5);
      if (tcNext !== 62 && tcNext > 32) {
        cPos = tcStart + 5;
        continue;
      }
      const tcEnd = rowXml.indexOf('</w:tc>', tcStart);
      if (tcEnd < 0) break;
      cells.push(extractAllTextTags(rowXml.slice(tcStart, tcEnd), 'w:t').trim());
      cPos = tcEnd + 7;
    }
    if (cells.length > 0) rows.push(cells);
    rPos = trEnd + 7;
  }
  return rows;
}

function readDocxArtifact(
  parts: Map<string, Uint8Array>,
  options: ReadArtifactOptions,
): Record<string, unknown> {
  const docBytes = parts.get('word/document.xml');
  if (!docBytes) {
    throw new OfficeModuleError('DOCUMENT_NOT_FOUND', 'word/document.xml not found in DOCX artifact');
  }
  const xml = partText(docBytes);
  const mediaParts = collectMediaParts(parts);

  const paragraphs: Array<{ index: number; text: string; headingLevel: number | null }> = [];
  const tables: string[][][] = [];
  let explicitPageBreaks = 0;
  let totalChars = 0;

  let pos = xml.indexOf('<w:body');
  if (pos < 0) pos = 0;

  while (pos < xml.length) {
    const nextP = xml.indexOf('<w:p', pos);
    const nextTbl = xml.indexOf('<w:tbl', pos);
    if (nextP < 0 && nextTbl < 0) break;

    if (nextTbl >= 0 && (nextP < 0 || nextTbl < nextP)) {
      const tblNext = xml.charCodeAt(nextTbl + 6);
      if (tblNext !== 62 && tblNext > 32) {
        pos = nextTbl + 6;
        continue;
      }
      const tblEnd = xml.indexOf('</w:tbl>', nextTbl);
      if (tblEnd < 0) break;
      const rows = extractDocxTableRows(xml.slice(nextTbl, tblEnd + 8));
      tables.push(rows);
      for (const r of rows) {
        for (const c of r) totalChars += c.length;
      }
      pos = tblEnd + 8;
      continue;
    }

    const pNext = xml.charCodeAt(nextP + 4);
    if (pNext !== 62 && pNext > 32 && pNext !== 47) {
      pos = nextP + 4;
      continue;
    }
    const pGt = xml.indexOf('>', nextP);
    if (pGt < 0) break;
    if (xml.charCodeAt(pGt - 1) === 47) {
      pos = pGt + 1;
      continue;
    }
    const pEnd = xml.indexOf('</w:p>', pGt + 1);
    if (pEnd < 0) break;

    const parsed = extractDocxParagraphText(xml.slice(pGt + 1, pEnd));
    explicitPageBreaks += parsed.pageBreaks;
    if (parsed.text.length > 0) {
      totalChars += parsed.text.length;
      paragraphs.push({
        index: paragraphs.length,
        text: parsed.text,
        headingLevel: parsed.headingLevel,
      });
    }
    pos = pEnd + 6;
  }

  const mode = options.mode ?? 'summary';
  const estimatedPages = Math.max(explicitPageBreaks + 1, Math.ceil(totalChars / 1800), 1);

  if (mode === 'summary') {
    const outline: Array<{ index: number; level: number; heading: string; firstSentence: string }> = [];
    const keyLines: Array<{ index: number; text: string }> = [];

    for (let i = 0; i < paragraphs.length; i++) {
      const p = paragraphs[i]!;
      if (p.headingLevel !== null) {
        if (outline.length < 30) {
          let firstSentence = '';
          for (let j = i + 1; j < paragraphs.length; j++) {
            const nextP = paragraphs[j]!;
            if (nextP.headingLevel !== null) break;
            if (nextP.text.length > 0) {
              firstSentence = nextP.text.length > 140 ? `${nextP.text.slice(0, 137)}...` : nextP.text;
              break;
            }
          }
          outline.push({
            index: p.index,
            level: p.headingLevel,
            heading: p.text.length > 100 ? `${p.text.slice(0, 97)}...` : p.text,
            firstSentence,
          });
        }
      } else if (keyLines.length < 15 && KPI_LINE_RE.test(p.text)) {
        keyLines.push({
          index: p.index,
          text: p.text.length > 140 ? `${p.text.slice(0, 137)}...` : p.text,
        });
      }
    }

    const tableSummaries = tables.slice(0, 10).map((rows, index) => ({
      index,
      rowCount: rows.length,
      colCount: rows[0]?.length ?? 0,
      headers: (rows[0] ?? []).slice(0, 10),
      ...(rows[1] ? { sampleRow: rows[1].slice(0, 10) } : {}),
    }));

    const summary: Record<string, unknown> = {
      kind: 'docx',
      mode: 'summary',
      paragraphCount: paragraphs.length,
      tableCount: tables.length,
      totalChars,
      estimatedPages,
      outline,
      keyLines,
      tables: tableSummaries,
      mediaParts,
    };

    if (JSON.stringify(summary).length > 7800) {
      summary.outline = outline.slice(0, 15);
      summary.keyLines = keyLines.slice(0, 8);
      summary.tables = tableSummaries.slice(0, 5);
    }
    return summary;
  }

  // mode === 'content'
  const offset = Math.max(0, options.offset ?? 0);
  const limit = Math.min(200, Math.max(1, options.limit ?? 40));

  if (options.find) {
    const findLower = options.find.toLowerCase();
    const matches: Array<{
      index: number;
      text: string;
      before: string | null;
      after: string | null;
    }> = [];
    for (let i = 0; i < paragraphs.length && matches.length < limit; i++) {
      const p = paragraphs[i]!;
      if (p.text.toLowerCase().includes(findLower)) {
        matches.push({
          index: p.index,
          text: p.text,
          before: i > 0 ? paragraphs[i - 1]!.text : null,
          after: i + 1 < paragraphs.length ? paragraphs[i + 1]!.text : null,
        });
      }
    }
    return {
      kind: 'docx',
      mode: 'content',
      find: options.find,
      matchCount: matches.length,
      matches,
    };
  }

  return {
    kind: 'docx',
    mode: 'content',
    totalParagraphs: paragraphs.length,
    offset,
    limit,
    paragraphs: paragraphs.slice(offset, offset + limit),
    tables: tables.slice(0, 10),
  };
}

/* --- PPTX Fast Reader --- */

function extractPptxTables(xml: string): string[][][] {
  const tables: string[][][] = [];
  let pos = 0;
  while (true) {
    const tblStart = xml.indexOf('<a:tbl', pos);
    if (tblStart < 0) break;
    const nextChar = xml.charCodeAt(tblStart + 6);
    if (nextChar !== 62 && nextChar > 32) {
      pos = tblStart + 6;
      continue;
    }
    const tblEnd = xml.indexOf('</a:tbl>', tblStart);
    if (tblEnd < 0) break;
    const tblXml = xml.slice(tblStart, tblEnd);

    const rows: string[][] = [];
    let rPos = 0;
    while (true) {
      const trStart = tblXml.indexOf('<a:tr', rPos);
      if (trStart < 0) break;
      const trEnd = tblXml.indexOf('</a:tr>', trStart);
      if (trEnd < 0) break;
      const trXml = tblXml.slice(trStart, trEnd);

      const cells: string[] = [];
      let cPos = 0;
      while (true) {
        const tcStart = trXml.indexOf('<a:tc', cPos);
        if (tcStart < 0) break;
        const tcEnd = trXml.indexOf('</a:tc>', tcStart);
        if (tcEnd < 0) break;
        cells.push(extractAllTextTags(trXml.slice(tcStart, tcEnd), 'a:t').trim());
        cPos = tcEnd + 7;
      }
      if (cells.length > 0) rows.push(cells);
      rPos = trEnd + 7;
    }
    if (rows.length > 0) tables.push(rows);
    pos = tblEnd + 8;
  }
  return tables;
}

function extractPptxTextBlocks(xml: string): string[] {
  const blocks: string[] = [];
  let pos = 0;
  while (true) {
    const pStart = xml.indexOf('<a:p', pos);
    if (pStart < 0) break;
    const nextChar = xml.charCodeAt(pStart + 4);
    if (nextChar !== 62 && nextChar > 32 && nextChar !== 47) {
      pos = pStart + 4;
      continue;
    }
    const gt = xml.indexOf('>', pStart);
    if (gt < 0) break;
    if (xml.charCodeAt(gt - 1) === 47) {
      pos = gt + 1;
      continue;
    }
    const pEnd = xml.indexOf('</a:p>', gt + 1);
    if (pEnd < 0) break;
    const txt = extractAllTextTags(xml.slice(gt + 1, pEnd), 'a:t').trim();
    if (txt.length > 0) blocks.push(txt);
    pos = pEnd + 6;
  }
  return blocks;
}

function readPptxArtifact(
  parts: Map<string, Uint8Array>,
  options: ReadArtifactOptions,
): Record<string, unknown> {
  const slideEntries: Array<{ slideIndex: number; partName: string }> = [];
  for (const name of parts.keys()) {
    const m = /^ppt\/slides\/slide(\d+)\.xml$/i.exec(name);
    if (m) {
      slideEntries.push({ slideIndex: Number(m[1]), partName: name });
    }
  }
  slideEntries.sort((a, b) => a.slideIndex - b.slideIndex);
  const mediaParts = collectMediaParts(parts);
  const mode = options.mode ?? 'summary';

  const parsedSlides = slideEntries.map((entry) => {
    const xml = partText(parts.get(entry.partName)!);
    return {
      slideIndex: entry.slideIndex,
      textBlocks: extractPptxTextBlocks(xml),
      tables: extractPptxTables(xml),
    };
  });

  if (mode === 'summary') {
    return {
      kind: 'pptx',
      mode: 'summary',
      slideCount: parsedSlides.length,
      slides: parsedSlides.map((s) => ({
        slideIndex: s.slideIndex,
        title: s.textBlocks[0] ?? '',
        textBlocks: s.textBlocks.slice(0, 12),
        tables: s.tables.map((t) => ({
          rowCount: t.length,
          colCount: t[0]?.length ?? 0,
          headers: t[0] ?? [],
        })),
      })),
      mediaParts,
    };
  }

  let filtered = parsedSlides;
  if (options.slideIndex !== undefined) {
    filtered = filtered.filter((s) => s.slideIndex === options.slideIndex);
  }
  if (options.find) {
    const q = options.find.toLowerCase();
    filtered = filtered.filter(
      (s) =>
        s.textBlocks.some((b) => b.toLowerCase().includes(q)) ||
        s.tables.some((t) => t.some((r) => r.some((c) => c.toLowerCase().includes(q)))),
    );
  }
  const offset = Math.max(0, options.offset ?? 0);
  const limit = Math.min(100, Math.max(1, options.limit ?? 50));

  return {
    kind: 'pptx',
    mode: 'content',
    slideCount: parsedSlides.length,
    slides: filtered.slice(offset, offset + limit),
    mediaParts,
  };
}

/* -------------------------------------------------------------------------- */
/* High-Leverage Structured Builders                                          */
/* -------------------------------------------------------------------------- */

interface PptxSlideContentSpec {
  title?: string;
  subtitle?: string;
  bullets?: string[];
  blocks?: Array<{ heading?: string; text: string }>;
  table?: { headers: string[]; rows: string[][] };
  notes?: string;
}

async function buildPptxFromContent(
  title: string | undefined,
  content: Record<string, unknown> | undefined,
): Promise<Uint8Array> {
  const deck = new PptxGenJS();
  deck.layout = 'LAYOUT_16x9';
  deck.title = title ?? 'Office Presentation';
  deck.author = 'HD2Lab';

  const rawSlides = Array.isArray(content?.slides) ? (content.slides as PptxSlideContentSpec[]) : [];
  const slides: PptxSlideContentSpec[] =
    rawSlides.length > 0
      ? rawSlides
      : [{ title: title ?? 'Presentation', subtitle: 'Generated by HD2Lab Office MCP' }];

  for (const spec of slides) {
    const slide = deck.addSlide();
    let cursorY = 0.35;

    if (spec.title) {
      slide.addText(spec.title, {
        x: 0.5,
        y: cursorY,
        w: 9.0,
        h: 0.55,
        fontSize: 22,
        bold: true,
        color: '0F172A',
      });
      cursorY += 0.62;
    }

    if (spec.subtitle) {
      slide.addText(spec.subtitle, {
        x: 0.5,
        y: cursorY,
        w: 9.0,
        h: 0.35,
        fontSize: 13,
        color: '475569',
      });
      cursorY += 0.42;
    }

    if (Array.isArray(spec.bullets) && spec.bullets.length > 0) {
      const bulletHeight = Math.min(2.1, Math.max(0.75, spec.bullets.length * 0.34));
      slide.addText(
        spec.bullets.map((b) => ({
          text: String(b),
          options: { bullet: true, fontSize: 13, color: '1E293B', breakLine: true },
        })),
        {
          x: 0.55,
          y: cursorY,
          w: 8.9,
          h: bulletHeight,
          valign: 'top',
        },
      );
      cursorY += bulletHeight + 0.16;
    }

    if (Array.isArray(spec.blocks) && spec.blocks.length > 0) {
      const count = spec.blocks.length;
      const gap = 0.2;
      const totalW = 9.0;
      const cols = Math.min(count, 3);
      const cardW = (totalW - gap * (cols - 1)) / cols;
      const cardH = Math.min(1.4, Math.max(0.9, (5.2 - cursorY) * 0.45));

      for (let i = 0; i < Math.min(count, 6); i++) {
        const block = spec.blocks[i]!;
        const col = i % cols;
        const row = Math.floor(i / cols);
        const bx = 0.5 + col * (cardW + gap);
        const by = cursorY + row * (cardH + 0.15);
        if (by + cardH > 5.4) break;

        const runs: Array<{ text: string; options?: Record<string, unknown> }> = [];
        if (block.heading) {
          runs.push({ text: `${block.heading}\n`, options: { bold: true, fontSize: 12, color: '0F172A' } });
        }
        runs.push({ text: String(block.text ?? ''), options: { fontSize: 11, color: '334155' } });
        slide.addText(runs, {
          x: bx,
          y: by,
          w: cardW,
          h: cardH,
          fill: { color: 'F8FAFC' },
          line: { color: 'CBD5E1', width: 1 },
          margin: [6, 8, 6, 8],
          valign: 'top',
        });
      }
      const rowsUsed = Math.ceil(Math.min(count, 6) / cols);
      cursorY += rowsUsed * (cardH + 0.15) + 0.1;
    }

    if (spec.table && Array.isArray(spec.table.headers)) {
      const allRows: string[][] = [
        spec.table.headers.map(String),
        ...(Array.isArray(spec.table.rows) ? spec.table.rows.map((r) => r.map(String)) : []),
      ];
      if (allRows.length > 0 && allRows[0]!.length > 0) {
        const tableRows = allRows.map((row, rowIdx) =>
          row.map((cell) => ({
            text: cell,
            options:
              rowIdx === 0
                ? { bold: true, fill: { color: '1E3A5F' }, color: 'FFFFFF' }
                : { fill: { color: rowIdx % 2 === 1 ? 'FFFFFF' : 'F1F5F9' }, color: '0F172A' },
          })),
        );
        slide.addTable(tableRows, {
          x: 0.5,
          y: Math.min(cursorY, 4.2),
          w: 9.0,
          fontSize: 11,
          border: { type: 'solid', color: 'CBD5E1', pt: 1 },
        });
      }
    }

    if (spec.notes) {
      slide.addNotes(spec.notes);
    }
  }

  const out = await deck.write({ outputType: 'uint8array' });
  if (!(out instanceof Uint8Array)) {
    throw new OfficeModuleError('INTERNAL', `pptxgenjs returned unexpected output type: ${typeof out}`);
  }
  return out;
}

interface XlsxSheetContentSpec {
  name: string;
  headers?: string[];
  rows?: Array<Array<string | number | boolean | null>>;
}

function buildXlsxFromContent(
  title: string | undefined,
  content: Record<string, unknown> | undefined,
): Uint8Array {
  const rawSheets = Array.isArray(content?.sheets) ? (content.sheets as XlsxSheetContentSpec[]) : [];
  const specs: XlsxSheetContentSpec[] =
    rawSheets.length > 0 ? rawSheets : [{ name: 'Sheet1', rows: [['Info', title ?? 'Workbook']] }];

  const workbook: Workbook = createWorkbook({
    ...(title ? { meta: { title } } : {}),
    sheets: specs.map((s) => {
      const combinedRows: Cell[][] = [];
      if (Array.isArray(s.headers) && s.headers.length > 0) {
        combinedRows.push(s.headers.map((h) => ({ value: h })));
      }
      if (Array.isArray(s.rows)) {
        for (const r of s.rows) {
          combinedRows.push(r.map((val) => ({ value: val })));
        }
      }
      return {
        name: s.name || 'Sheet1',
        rows: combinedRows,
      };
    }),
  });

  return writeXlsxBrowser(workbook);
}

interface DocxSectionSpec {
  heading: string;
  body: string;
}

interface DocxTableSpec {
  headers: string[];
  rows: string[][];
}

async function buildDocxFromContent(
  title: string | undefined,
  content: Record<string, unknown> | undefined,
): Promise<Uint8Array> {
  const children: Array<Paragraph | Table> = [];

  if (title) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.TITLE,
        children: [new TextRun({ text: title, bold: true })],
      }),
    );
  }

  const sections = Array.isArray(content?.sections) ? (content.sections as DocxSectionSpec[]) : [];
  for (const sec of sections) {
    if (sec.heading) {
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: String(sec.heading), bold: true })],
        }),
      );
    }
    if (sec.body) {
      for (const line of String(sec.body).split('\n')) {
        if (line.trim().length > 0) {
          children.push(new Paragraph({ children: [new TextRun({ text: line })] }));
        }
      }
    }
  }

  const paragraphs = Array.isArray(content?.paragraphs) ? content.paragraphs : [];
  for (const item of paragraphs) {
    if (typeof item === 'string') {
      children.push(new Paragraph({ children: [new TextRun({ text: item })] }));
    } else if (item && typeof item === 'object') {
      const obj = item as { text?: string; heading?: boolean; bold?: boolean };
      children.push(
        new Paragraph({
          ...(obj.heading ? { heading: HeadingLevel.HEADING_1 } : {}),
          children: [new TextRun({ text: String(obj.text ?? ''), ...(obj.bold ? { bold: true } : {}) })],
        }),
      );
    }
  }

  const tables = Array.isArray(content?.tables) ? (content.tables as DocxTableSpec[]) : [];
  for (const tbl of tables) {
    const allRows: string[][] = [];
    if (Array.isArray(tbl.headers) && tbl.headers.length > 0) {
      allRows.push(tbl.headers.map(String));
    }
    if (Array.isArray(tbl.rows)) {
      for (const r of tbl.rows) {
        allRows.push(r.map(String));
      }
    }
    if (allRows.length > 0) {
      children.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: allRows.map(
            (row, rowIdx) =>
              new TableRow({
                children: row.map(
                  (cell) =>
                    new TableCell({
                      children: [
                        new Paragraph({
                          children: [new TextRun({ text: cell, ...(rowIdx === 0 ? { bold: true } : {}) })],
                        }),
                      ],
                    }),
                ),
              }),
          ),
        }),
      );
    }
  }

  if (children.length === 0) {
    children.push(new Paragraph({ children: [new TextRun({ text: title ?? 'Office Document' })] }));
  }

  const doc = new Document({
    title: title ?? 'Office Document',
    creator: 'HD2Lab',
    sections: [{ children }],
  });

  const buffer = await Packer.toArrayBuffer(doc);
  return normalizeCoreProperties(new Uint8Array(buffer), '2026-01-01T00:00:00Z');
}

/* -------------------------------------------------------------------------- */
/* ArtifactStore                                                              */
/* -------------------------------------------------------------------------- */

export class ArtifactStore {
  private readonly sessions = new Map<string, SessionBucket>();
  private readonly ttlMs: number;
  private cleanupTimer: ReturnType<typeof setInterval> | null = null;

  constructor(options: ArtifactStoreOptions = {}) {
    this.ttlMs = options.ttlMs ?? DEFAULT_ARTIFACT_TTL_MS;
    const intervalMs = options.cleanupIntervalMs ?? 10 * 60 * 1000;
    if (intervalMs > 0) {
      this.cleanupTimer = setInterval(() => {
        this.cleanupExpired();
      }, intervalMs);
      this.cleanupTimer.unref();
    }
  }

  dispose(): void {
    if (this.cleanupTimer !== null) {
      clearInterval(this.cleanupTimer);
      this.cleanupTimer = null;
    }
  }

  cleanupExpired(now = Date.now()): number {
    let removed = 0;
    for (const [sessionId, bucket] of this.sessions.entries()) {
      if (now - bucket.lastAccessedAt > this.ttlMs) {
        this.sessions.delete(sessionId);
        removed++;
      }
    }
    return removed;
  }

  private getOrCreateBucket(sessionId: string): SessionBucket {
    const now = Date.now();
    const existing = this.sessions.get(sessionId);
    if (existing) {
      if (now - existing.lastAccessedAt > this.ttlMs) {
        this.sessions.delete(sessionId);
      } else {
        existing.lastAccessedAt = now;
        return existing;
      }
    }
    const created: SessionBucket = { artifacts: new Map(), lastAccessedAt: now };
    this.sessions.set(sessionId, created);
    return created;
  }

  private touchBucket(sessionId: string): SessionBucket | undefined {
    const now = Date.now();
    const bucket = this.sessions.get(sessionId);
    if (!bucket) return undefined;
    if (now - bucket.lastAccessedAt > this.ttlMs) {
      this.sessions.delete(sessionId);
      return undefined;
    }
    bucket.lastAccessedAt = now;
    return bucket;
  }

  list(sessionId: string): ArtifactMetadata[] {
    const bucket = this.touchBucket(sessionId);
    if (!bucket) return [];
    return [...bucket.artifacts.values()].map(toMetadata);
  }

  upload(
    sessionId: string,
    name: string,
    bytes: Uint8Array,
    role: ArtifactRole = 'source',
  ): ArtifactMetadata {
    if (!name || typeof name !== 'string') {
      throw new OfficeModuleError('INVALID_REQUEST', 'Artifact filename is required');
    }
    if (bytes.length > MAX_ARTIFACT_UPLOAD_BYTES) {
      throw new OfficeModuleError(
        'INVALID_REQUEST',
        `Artifact exceeds maximum upload size (${MAX_ARTIFACT_UPLOAD_BYTES} bytes)`,
      );
    }
    const kind = inferArtifactKind(name);
    const validRole = validateRole(role);
    const bucket = this.getOrCreateBucket(sessionId);
    const artifactId = randomUUID();
    const record: ArtifactRecord = {
      artifactId,
      sessionId,
      name,
      kind,
      role: validRole,
      revision: 1,
      sizeBytes: bytes.length,
      updatedAt: new Date().toISOString(),
      bytes,
    };
    bucket.artifacts.set(artifactId, record);
    return toMetadata(record);
  }

  setRole(sessionId: string, artifactId: string, role: ArtifactRole): ArtifactMetadata {
    const record = this.get(sessionId, artifactId);
    record.role = validateRole(role);
    record.updatedAt = new Date().toISOString();
    return toMetadata(record);
  }

  get(sessionId: string, artifactId: string): ArtifactRecord {
    const bucket = this.touchBucket(sessionId);
    const record = bucket?.artifacts.get(artifactId);
    if (!record) {
      throw new OfficeModuleError(
        'DOCUMENT_NOT_FOUND',
        `Artifact "${artifactId}" not found in session "${sessionId}"`,
      );
    }
    return record;
  }

  remove(sessionId: string, artifactId: string): boolean {
    const bucket = this.touchBucket(sessionId);
    if (!bucket) {
      throw new OfficeModuleError(
        'DOCUMENT_NOT_FOUND',
        `Artifact "${artifactId}" not found in session "${sessionId}"`,
      );
    }
    const deleted = bucket.artifacts.delete(artifactId);
    if (!deleted) {
      throw new OfficeModuleError(
        'DOCUMENT_NOT_FOUND',
        `Artifact "${artifactId}" not found in session "${sessionId}"`,
      );
    }
    return true;
  }

  readArtifact(
    sessionId: string,
    artifactId: string,
    options: ReadArtifactOptions = {},
  ): Record<string, unknown> {
    const record = this.get(sessionId, artifactId);
    const parts = unzipMap(record.bytes);

    let data: Record<string, unknown>;
    switch (record.kind) {
      case 'xlsx':
        data = readXlsxArtifact(parts, options);
        break;
      case 'docx':
        data = readDocxArtifact(parts, options);
        break;
      case 'pptx':
        data = readPptxArtifact(parts, options);
        break;
    }

    return {
      artifact: toMetadata(record),
      ...data,
    };
  }

  async createArtifact(input: CreateArtifactInput): Promise<{
    artifact: ArtifactMetadata;
    summary: Record<string, unknown>;
  }> {
    const kind = input.format;
    if (kind !== 'docx' && kind !== 'xlsx' && kind !== 'pptx') {
      throw new OfficeModuleError('INVALID_REQUEST', `Unsupported format: ${String(kind)}`);
    }
    const role = input.role ?? 'output';
    if (role !== 'output' && role !== 'target') {
      throw new OfficeModuleError('INVALID_REQUEST', `Invalid create role "${role}". Expected output or target.`);
    }

    const filename = input.filename.toLowerCase().endsWith(`.${kind}`)
      ? input.filename
      : `${input.filename}.${kind}`;

    let bytes: Uint8Array;
    if (kind === 'pptx') {
      bytes = await buildPptxFromContent(input.title, input.content);
    } else if (kind === 'xlsx') {
      bytes = buildXlsxFromContent(input.title, input.content);
    } else {
      bytes = await buildDocxFromContent(input.title, input.content);
    }

    if (input.ops && input.ops.length > 0) {
      const executed = await executeEngineOps(kind, bytes, input.ops);
      bytes = executed.bytes;
    }

    const artifact = this.upload(input.sessionId, filename, bytes, role);
    const summary = this.readArtifact(input.sessionId, artifact.artifactId, { mode: 'summary' });
    return { artifact, summary };
  }

  async applyArtifactChanges(input: ApplyArtifactChangesInput): Promise<{
    artifact: ArtifactMetadata;
    opCount: number;
    results: Array<{ functionId: string; ok: boolean; data?: unknown }>;
  }> {
    const record = this.get(input.sessionId, input.artifactId);
    if (input.expectedRevision !== undefined && record.revision !== input.expectedRevision) {
      throw new OfficeModuleError(
        'STALE_REVISION',
        `Revision mismatch: expected ${input.expectedRevision}, current is ${record.revision}`,
        { details: { expectedRevision: input.expectedRevision, currentRevision: record.revision } },
      );
    }
    if (!Array.isArray(input.ops) || input.ops.length === 0) {
      throw new OfficeModuleError('INVALID_REQUEST', 'ops must be a non-empty array');
    }

    const { bytes, results } = await executeEngineOps(record.kind, record.bytes, input.ops);
    record.bytes = bytes;
    record.sizeBytes = bytes.length;
    record.revision += 1;
    record.updatedAt = new Date().toISOString();

    return {
      artifact: toMetadata(record),
      opCount: results.length,
      results,
    };
  }

  async copyArtifactMedia(input: CopyArtifactMediaInput): Promise<{
    artifact: ArtifactMetadata;
    sourcePartName: string;
    mimeType: string;
    byteLength: number;
  }> {
    const source = this.get(input.sessionId, input.sourceArtifactId);
    const target = this.get(input.sessionId, input.targetArtifactId);

    const pkg = OoxmlPackage.open(source.bytes);
    let sourcePartName = input.sourcePartName;
    if (!sourcePartName) {
      const candidates = [...pkg.parts.keys()].filter((name) => MEDIA_PART_RE.test(name)).sort();
      sourcePartName = candidates[0];
      if (!sourcePartName) {
        throw new OfficeModuleError(
          'DOCUMENT_NOT_FOUND',
          `No media parts found in source artifact "${source.name}"`,
        );
      }
    }

    const mediaOutcome = readRasterMediaPart(
      { parts: pkg.parts, contentTypeOf: (name) => pkg.contentTypeOf(name) },
      sourcePartName,
    );
    if (!mediaOutcome.ok) {
      throw new OfficeModuleError(
        mediaOutcome.code === 'PART_NOT_FOUND' ? 'DOCUMENT_NOT_FOUND' : 'INVALID_REQUEST',
        mediaOutcome.message,
        { details: { reason: mediaOutcome.reason, partName: sourcePartName } },
      );
    }

    const hint = input.targetHint ?? {};
    const mimeType = mediaOutcome.mimeType === 'image/jpeg' ? 'image/jpeg' : 'image/png';
    let op: ArtifactOperation;

    if (typeof hint.partName === 'string' && hint.partName.length > 0) {
      op = {
        functionId: `${target.kind}.image.replace`,
        request: {
          partName: hint.partName,
          dataBase64: mediaOutcome.dataBase64,
          ...(target.kind === 'xlsx' ? { mimeType } : {}),
        },
      };
    } else if (target.kind === 'pptx') {
      op = {
        functionId: 'pptx.image.insert',
        request: {
          slideIndex: typeof hint.slideIndex === 'number' ? hint.slideIndex : 1,
          dataBase64: mediaOutcome.dataBase64,
          mimeType,
          x: typeof hint.x === 'number' ? hint.x : 914400,
          y: typeof hint.y === 'number' ? hint.y : 914400,
          cx: typeof hint.cx === 'number' ? hint.cx : 2743200,
          cy: typeof hint.cy === 'number' ? hint.cy : 1828800,
        },
      };
    } else if (target.kind === 'xlsx') {
      let sheetName = typeof hint.sheet === 'string' ? hint.sheet : undefined;
      if (!sheetName) {
        const targetSheets = resolveWorkbookSheets(unzipMap(target.bytes));
        sheetName = targetSheets[0]?.name ?? 'Sheet1';
      }
      op = {
        functionId: 'xlsx.image.insert',
        request: {
          sheet: sheetName,
          dataBase64: mediaOutcome.dataBase64,
          mimeType,
          fromCol: typeof hint.fromCol === 'number' ? hint.fromCol : 0,
          fromRow: typeof hint.fromRow === 'number' ? hint.fromRow : 0,
          toCol: typeof hint.toCol === 'number' ? hint.toCol : 4,
          toRow: typeof hint.toRow === 'number' ? hint.toRow : 8,
        },
      };
    } else {
      op = {
        functionId: 'docx.image.insert',
        request: {
          dataBase64: mediaOutcome.dataBase64,
          mimeType,
          widthEmu: typeof hint.widthEmu === 'number' ? hint.widthEmu : 2743200,
          heightEmu: typeof hint.heightEmu === 'number' ? hint.heightEmu : 1828800,
        },
      };
    }

    const updated = await executeEngineOps(target.kind, target.bytes, [op]);
    target.bytes = updated.bytes;
    target.sizeBytes = updated.bytes.length;
    target.revision += 1;
    target.updatedAt = new Date().toISOString();

    return {
      artifact: toMetadata(target),
      sourcePartName,
      mimeType: mediaOutcome.mimeType,
      byteLength: mediaOutcome.byteLength,
    };
  }
}
