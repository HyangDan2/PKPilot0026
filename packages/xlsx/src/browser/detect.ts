/**
 * 형식 탐지 — 확장자 + ZIP/OPC 내부 구조 이중 검증 (B106).
 *
 * 확장자만 믿지 않는다: 실제 ZIP 시그니처, `[Content_Types].xml` 존재,
 * 주 파트(spreadsheetml/presentationml/wordprocessingml) 선언까지 확인한다.
 */
import { strFromU8 } from 'fflate';

import { children, attr, parseXml, child } from './xml.js';
import {
  DEFAULT_ZIP_LIMITS,
  ZipFormatError,
  hasCfbSignature,
  hasZipSignature,
  readZip,
} from './zip.js';
import type { ZipLimits, ZipReadResult } from './zip.js';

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
      reason: hasCfbSignature(bytes)
        ? '암호화된 OOXML(CFB/OLE 컨테이너)입니다 — 열지 않습니다.'
        : looksLikeText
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

export type XlsxFormatErrorCode =
  | 'not-zip'
  | 'not-opc'
  | 'not-xlsx'
  | 'extension-mismatch'
  | 'INVALID_PACKAGE'
  | 'LIMIT_EXCEEDED'
  | 'UNSUPPORTED_FEATURE';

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
 *
 * WO-0004B — 구조 방어(암호화·관계 정합성·DOCTYPE)까지 이 게이트에서 본다.
 */
export function assertXlsx(
  bytes: Uint8Array,
  fileName?: string,
  options: AssertXlsxOptions = {},
): FormatProbe {
  const probe = probeFormat(bytes, fileName);
  if (hasCfbSignature(bytes)) {
    throw new XlsxFormatError(
      'UNSUPPORTED_FEATURE',
      '암호화된 OOXML(CFB/OLE 컨테이너)은 열지 않습니다 — 암호를 푼 뒤 다시 시도하세요.',
      probe,
    );
  }
  if (!probe.isZip) {
    throw new XlsxFormatError('not-zip', probe.reason, probe);
  }
  // ZIP이지만 OPC로 판정되지 않은 경우(탐지 단계는 기본 한도로 먼저 읽는다),
  // 호출자가 준 한도로 다시 읽어 실제 방어선 오류·구조를 판정한다.
  let archive: ZipReadResult | null = null;
  if (probe.format === 'zip' || !probe.hasContentTypes) {
    try {
      archive = readZip(bytes, options.limits ?? DEFAULT_ZIP_LIMITS);
    } catch (cause) {
      if (cause instanceof ZipFormatError) {
        throw new XlsxFormatError(cause.code, cause.message, probe);
      }
      throw new XlsxFormatError(
        'INVALID_PACKAGE',
        cause instanceof Error ? cause.message : String(cause),
        probe,
      );
    }
    if (!archive.names.includes('[Content_Types].xml')) {
      throw new XlsxFormatError('INVALID_PACKAGE', 'OPC 필수 파트 [Content_Types].xml 이 없습니다.', probe);
    }
    const main = findMainPart(archive);
    if (main.part === null || main.contentType === null) {
      throw new XlsxFormatError('INVALID_PACKAGE', 'OPC 주 파트 선언이 없습니다.', probe);
    }
    if (!main.contentType.includes('spreadsheetml')) {
      throw new XlsxFormatError('not-xlsx', `이 파일은 ${main.contentType} 형식입니다 (XLSX가 아님).`, probe);
    }
  }
  if (archive === null && probe.format !== 'xlsx') {
    throw new XlsxFormatError(
      'not-xlsx',
      `이 파일은 ${probe.format.toUpperCase()} 형식입니다 (XLSX가 아님).`,
      probe,
    );
  }
  if (archive === null && probe.extensionMatches === false) {
    throw new XlsxFormatError(
      'extension-mismatch',
      `확장자(.${probe.extension ?? '?'})와 내부 형식(XLSX)이 다릅니다.`,
      probe,
    );
  }
  if (options.structure !== false) {
    try {
      const structured = archive ?? readZip(bytes, options.limits ?? DEFAULT_ZIP_LIMITS);
      validateXlsxStructure(structured, probe.mainPart ?? 'xl/workbook.xml', probe);
    } catch (cause) {
      if (cause instanceof XlsxFormatError) throw cause;
      if (cause instanceof ZipFormatError) {
        throw new XlsxFormatError(cause.code, cause.message, probe);
      }
      throw new XlsxFormatError(
        'INVALID_PACKAGE',
        cause instanceof Error ? cause.message : String(cause),
        probe,
      );
    }
  }
  return probe;
}

export interface AssertXlsxOptions {
  /** ZIP 전개 한도(기본 `DEFAULT_ZIP_LIMITS`). */
  readonly limits?: ZipLimits;
  /** 구조 게이트(관계·암호화·DOCTYPE)를 건너뛴다(테스트·복구 도구 전용). */
  readonly structure?: boolean;
}

export interface PackageStructureReport {
  readonly encrypted: boolean;
  readonly checkedRelationships: number;
  readonly checkedXmlParts: number;
}

const RELATIONSHIPS_PATTERN = /(^|\/)_rels\/([^/]+)\.rels$/;

function decodeXmlEntities(input: string): string {
  return input
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function resolveTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const stack: string[] = [];
  for (const segment of `${baseDir}${target}`.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') stack.pop();
    else stack.push(segment);
  }
  return stack.join('/');
}

function ownerDirOf(relsPart: string): string {
  const match = RELATIONSHIPS_PATTERN.exec(relsPart);
  if (match === null) return '';
  return relsPart.slice(0, relsPart.length - match[0].length + 1);
}

/**
 * OPC 수준 방어선 — 암호화 파트, DOCTYPE/ENTITY, 관계 대상 존재, 중복 관계 ID.
 * `archive`는 이미 ZIP 방어선을 통과한 상태여야 한다.
 */
export function validateXlsxStructure(
  archive: ZipReadResult,
  mainPart: string,
  probe: FormatProbe,
): PackageStructureReport {
  const names = new Set(archive.names);
  if (names.has('EncryptedPackage') || names.has('EncryptionInfo') || names.has('EncryptedPackage.xml')) {
    throw new XlsxFormatError(
      'UNSUPPORTED_FEATURE',
      '암호화된 OOXML 패키지(EncryptedPackage/EncryptionInfo)는 열지 않습니다.',
      probe,
    );
  }

  let checkedXmlParts = 0;
  let checkedRelationships = 0;
  for (const entry of archive.entries) {
    const isXml = entry.name.endsWith('.xml') || entry.name.endsWith('.rels') || entry.name.endsWith('.vml');
    if (!isXml) continue;
    if (entry.data.byteLength > 16 * 1024 * 1024) continue;
    const text = strFromU8(entry.data);
    checkedXmlParts += 1;
    if (/<!DOCTYPE/i.test(text) || /<!ENTITY/i.test(text)) {
      throw new XlsxFormatError(
        'INVALID_PACKAGE',
        `XML에 DOCTYPE/ENTITY 선언이 있습니다(안전하지 않음): ${entry.name}`,
        probe,
      );
    }
  }

  for (const entry of archive.entries) {
    if (!RELATIONSHIPS_PATTERN.test(entry.name)) continue;
    const ownerDir = ownerDirOf(entry.name);
    const root = child(parseXml(strFromU8(entry.data)), 'Relationships');
    const ids = new Set<string>();
    for (const rel of children(root, 'Relationship')) {
      const id = attr(rel, 'Id');
      const target = attr(rel, 'Target');
      const mode = attr(rel, 'TargetMode');
      if (target === undefined) continue;
      if (id !== undefined) {
        if (ids.has(id)) {
          throw new XlsxFormatError(
            'INVALID_PACKAGE',
            `관계 ID가 중복입니다: ${entry.name} ${id}`,
            probe,
          );
        }
        ids.add(id);
      }
      if (mode === 'External') continue;
      const decoded = decodeXmlEntities(target);
      if (decoded.startsWith('#') || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(decoded)) continue;
      const resolved = resolveTarget(ownerDir, decoded.split('#')[0] ?? decoded);
      if (resolved === '') continue;
      checkedRelationships += 1;
      if (!names.has(resolved)) {
        throw new XlsxFormatError(
          'INVALID_PACKAGE',
          `관계 대상 파트가 없습니다(DANGLING_RELATIONSHIP): ${entry.name} → ${resolved}`,
          probe,
        );
      }
    }
  }

  if (!names.has(mainPart)) {
    throw new XlsxFormatError('INVALID_PACKAGE', `주 파트가 없습니다: ${mainPart}`, probe);
  }
  return { encrypted: false, checkedRelationships, checkedXmlParts };
}
