/**
 * 형식 탐지 — 확장자 + ZIP/OPC 내부 구조 이중 검증 (B106).
 *
 * 확장자만 믿지 않는다: 실제 ZIP 시그니처, `[Content_Types].xml` 존재,
 * 주 파트(spreadsheetml/presentationml/wordprocessingml) 선언까지 확인한다.
 */
import { strFromU8 } from 'fflate';

import { children, attr, parseXml, child } from './xml.js';
import { ZipFormatError, hasZipSignature, readZip } from './zip.js';
import type { ZipReadResult } from './zip.js';

/** 계약(`@pkpilot0026/contracts`의 `DocumentFormat`)과 같은 값 집합 + 컨테이너 판정용 확장. */
export type ProbeFormat = 'xlsx' | 'pptx' | 'docx' | 'zip' | 'unknown';

export interface FormatProbe {
  /** 내부 구조로 판정한 포맷. 확장자와 다를 수 있다. */
  readonly format: ProbeFormat;
  /** 파일명 확장자(소문자, 점 제외). 없으면 `null`. */
  readonly extension: string | null;
  /** 확장자와 내부 구조가 일치하는지. 확장자를 주지 않았으면 `null`. */
  readonly extensionMatches: boolean | null;
  readonly isZip: boolean;
  readonly hasContentTypes: boolean;
  /** 주 파트 경로(예: `xl/workbook.xml`). */
  readonly mainPart: string | null;
  /** 주 파트의 OPC ContentType. */
  readonly contentType: string | null;
  /** 사람이 읽는 판정 근거. */
  readonly reason: string;
}

const MAIN_PART_TYPES: ReadonlyArray<readonly ['xlsx' | 'pptx' | 'docx', string]> = [
  ['xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'],
  ['pptx', 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'],
  ['docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'],
];

function extensionOf(fileName: string | undefined): string | null {
  if (fileName === undefined) return null;
  const match = /\.([A-Za-z0-9]+)$/.exec(fileName.trim());
  return match?.[1]?.toLowerCase() ?? null;
}

/** `[Content_Types].xml`에서 주 파트와 ContentType을 찾는다. */
export function findMainPart(archive: ZipReadResult): { part: string | null; contentType: string | null } {
  const entry = archive.entries.find((candidate) => candidate.name === '[Content_Types].xml');
  if (entry === undefined) return { part: null, contentType: null };
  const xml = parseXml(strFromU8(entry.data));
  const types = child(xml, 'Types');
  for (const override of children(types, 'Override')) {
    const partName = attr(override, 'PartName');
    const contentType = attr(override, 'ContentType');
    if (partName === undefined || contentType === undefined) continue;
    for (const [format, type] of MAIN_PART_TYPES) {
      if (contentType === type) return { part: partName.replace(/^\//, ''), contentType };
      // template 변형(.xltx 등)은 별도 포맷으로 다루지 않는다 — xlsx 계열로만 인식.
      if (format === 'xlsx' && contentType.includes('spreadsheetml') && contentType.includes('.main+xml')) {
        return { part: partName.replace(/^\//, ''), contentType };
      }
    }
  }
  return { part: null, contentType: null };
}

/** 바이트·파일명으로 포맷을 판정한다. 예외를 던지지 않는다(탐지 실패는 `unknown`). */
export function probeFormat(bytes: Uint8Array, fileName?: string): FormatProbe {
  const extension = extensionOf(fileName);
  const base = {
    extension,
    extensionMatches: null as boolean | null,
  };

  if (!hasZipSignature(bytes)) {
    const looksLikeText = bytes.byteLength > 0 && bytes.byteLength < 4_000_000 && isProbablyText(bytes);
    return {
      ...base,
      format: extension === 'csv' && looksLikeText ? 'unknown' : 'unknown',
      isZip: false,
      hasContentTypes: false,
      mainPart: null,
      contentType: null,
      reason: looksLikeText
        ? 'ZIP 시그니처가 없는 텍스트 파일입니다 (CSV/TSV는 XLSX가 아닙니다).'
        : 'ZIP 시그니처(PK)가 없습니다 (XLSX/PPTX/DOCX는 OPC ZIP 컨테이너).',
    };
  }

  let archive: ZipReadResult;
  try {
    archive = readZip(bytes);
  } catch (cause) {
    const detail = cause instanceof ZipFormatError ? cause.message : String(cause);
    return {
      ...base,
      format: 'zip',
      isZip: true,
      hasContentTypes: false,
      mainPart: null,
      contentType: null,
      extensionMatches: extension === 'zip' ? true : extension === null ? null : false,
      reason: `ZIP이지만 손상되었거나 잘렸습니다: ${detail}`,
    };
  }

  const hasContentTypes = archive.names.includes('[Content_Types].xml');
  const { part, contentType } = findMainPart(archive);
  const format: ProbeFormat =
    part === null || contentType === null
      ? 'zip'
      : contentType.includes('spreadsheetml')
        ? 'xlsx'
        : contentType.includes('presentationml')
          ? 'pptx'
          : contentType.includes('wordprocessingml')
            ? 'docx'
            : 'zip';

  const extensionMatches =
    extension === null ? null : extension === format || (extension === 'zip' && format === 'zip');

  const reason =
    part === null
      ? 'OPC이지만 주 파트(spreadsheetml/presentationml/wordprocessingml) 선언이 없습니다.'
      : `OPC 주 파트 ${part} (${format}) 를 확인했습니다.`;

  return {
    ...base,
    format,
    isZip: true,
    hasContentTypes,
    mainPart: part,
    contentType,
    extensionMatches,
    reason,
  };
}

function isProbablyText(bytes: Uint8Array): boolean {
  const limit = Math.min(bytes.byteLength, 512);
  for (let index = 0; index < limit; index += 1) {
    const byte = bytes[index] ?? 0;
    if (byte === 0) return false;
    if (byte < 0x09) return false;
  }
  return true;
}

export type XlsxFormatErrorCode = 'not-zip' | 'not-opc' | 'not-xlsx' | 'extension-mismatch';

export class XlsxFormatError extends Error {
  readonly code: XlsxFormatErrorCode;
  readonly probe: FormatProbe;

  constructor(code: XlsxFormatErrorCode, message: string, probe: FormatProbe) {
    super(message);
    this.name = 'XlsxFormatError';
    this.code = code;
    this.probe = probe;
  }
}

/**
 * XLSX로 열 수 있는지 검증한다. 통과하면 probe를, 아니면 `XlsxFormatError`를 던진다.
 * `fileName`을 주면 확장자와 내부 구조의 불일치까지 본다.
 */
export function assertXlsx(bytes: Uint8Array, fileName?: string): FormatProbe {
  const probe = probeFormat(bytes, fileName);
  if (!probe.isZip) {
    throw new XlsxFormatError('not-zip', probe.reason, probe);
  }
  if (!probe.hasContentTypes) {
    throw new XlsxFormatError('not-opc', 'OPC 필수 파트 [Content_Types].xml 이 없습니다.', probe);
  }
  if (probe.format !== 'xlsx') {
    throw new XlsxFormatError(
      'not-xlsx',
      `이 파일은 ${probe.format.toUpperCase()} 형식입니다 (XLSX가 아님).`,
      probe,
    );
  }
  if (probe.extensionMatches === false) {
    throw new XlsxFormatError(
      'extension-mismatch',
      `확장자(.${probe.extension ?? '?'})와 내부 형식(XLSX)이 다릅니다.`,
      probe,
    );
  }
  return probe;
}
