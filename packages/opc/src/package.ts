/**
 * OPC 패키지 모델 — 콘텐츠 타입, 관계 그래프, 파트 매니페스트, 구조 검증.
 *
 * `Map<partName, Uint8Array>` 위의 순수 조작이며 Node 빌트인을 쓰지 않는다.
 * 열기 → 조회 → (필요한 파트만) 쓰기 → 결정론적 저장이 전부다.
 */

import {
  DEFAULT_EXECUTION_LIMITS,
  FORMAT_DESCRIPTORS,
  type DocumentFormat,
  type ExecutionLimits,
} from '@pkpilot0026/contracts';
import { checkPackageLimits, sha256Hex } from '@pkpilot0026/core';

import {
  CONTENT_TYPES_PART,
  buildContentTypesXml,
  contentTypeOf,
  parseContentTypes,
  partsWithoutContentType,
  rebuildContentTypesXml,
  type ContentTypes,
} from './content-types.js';
import { PackageError } from './errors.js';
import {
  readAllRelationships,
  readRelationships,
  relsPartFor,
  resolveTarget,
  type Relationship,
} from './relationships.js';
import { isXmlPart, partText, textBytes, unzipMap, zipParts, type ZipEntry } from './zip.js';
import { xmlValidation } from './xml.js';

export interface OpenPackageOptions {
  /** 열 때 전체 구조 검증(관계 dangling·콘텐츠 타입·XML well-formedness). */
  validate?: boolean;
  limits?: ExecutionLimits;
}

export class OoxmlPackage {
  readonly parts: Map<string, Uint8Array>;
  readonly contentTypes: ContentTypes;
  readonly relationships: Map<string, Relationship[]>;

  private constructor(parts: Map<string, Uint8Array>) {
    this.parts = parts;
    this.contentTypes = parseContentTypes(parts.get(CONTENT_TYPES_PART));
    this.relationships = readAllRelationships(parts);
  }

  /** 바이트에서 패키지를 연다. 구조가 깨졌으면 `INVALID_PACKAGE`를 던진다. */
  static open(bytes: Uint8Array, options: OpenPackageOptions = {}): OoxmlPackage {
    const limits = options.limits ?? DEFAULT_EXECUTION_LIMITS;
    if (bytes.length === 0) throw new PackageError('INVALID_PACKAGE', '빈 입력이다');

    const parts = unzipMap(bytes);
    if (!parts.has(CONTENT_TYPES_PART)) {
      throw new PackageError('INVALID_PACKAGE', `${CONTENT_TYPES_PART}가 없다`);
    }

    let totalBytes = 0;
    let largest: { partName: string; bytes: number } | undefined;
    for (const [name, data] of parts) {
      totalBytes += data.length;
      if (!largest || data.length > largest.bytes) largest = { partName: name, bytes: data.length };
    }
    const violations = checkPackageLimits({ partCount: parts.size, totalBytes, ...(largest ? { largestPart: largest } : {}) }, limits);
    if (violations.length) {
      throw new PackageError('LIMIT_EXCEEDED', violations.map((v) => v.message).join('; '), {
        details: { violations },
      });
    }

    const pkg = new OoxmlPackage(parts);
    if (options.validate ?? false) {
      const validation = validatePackage(pkg);
      if (!validation.ok) {
        throw new PackageError('INVALID_PACKAGE', validation.errors.join('; '), {
          details: { errors: validation.errors },
        });
      }
    }
    return pkg;
  }

  get size(): number {
    return this.parts.size;
  }

  has(name: string): boolean {
    return this.parts.has(name);
  }

  /** 파트 텍스트. 없으면 `PART_NOT_FOUND`. */
  xml(name: string): string {
    const data = this.parts.get(name);
    if (!data) throw new PackageError('PART_NOT_FOUND', `${name} 파트가 없다`, { partName: name });
    return partText(data);
  }

  setXml(name: string, xml: string): void {
    this.parts.set(name, textBytes(xml));
  }

  /** 파트를 만들거나 교체하고 콘텐츠 타입 표를 맞춘다. */
  setPart(name: string, data: Uint8Array, contentType?: string): void {
    this.parts.set(name, data);
    if (contentType) {
      this.contentTypes.overrides.set(`/${name}`, contentType);
      this.rebuildContentTypes();
    }
  }

  removePart(name: string): void {
    this.parts.delete(name);
    this.contentTypes.overrides.delete(`/${name}`);
    this.relationships.delete(name);
    const relsPart = relsPartFor(name);
    this.parts.delete(relsPart);
    this.relationships.delete(name);
    this.rebuildContentTypes();
  }

  contentTypeOf(partName: string): string | null {
    return contentTypeOf(this.contentTypes, partName);
  }

  relationshipsOf(sourcePart: string): Relationship[] {
    return this.relationships.get(sourcePart) ?? [];
  }

  /** 관계 파트를 모델에서 다시 읽는다(파트를 직접 고친 뒤). */
  refreshRelationships(): void {
    this.relationships.clear();
    for (const [source, rels] of readAllRelationships(this.parts)) this.relationships.set(source, rels);
  }

  /** 관계 그래프에서 `kind` 마지막 조각이 일치하는 내부 타깃을 찾는다. */
  relatedTargets(sourcePart: string, kind: string): string[] {
    const out: string[] = [];
    for (const rel of this.relationshipsOf(sourcePart)) {
      if (!rel.type.endsWith(`/${kind}`)) continue;
      const target = resolveTarget(sourcePart, rel);
      if (target && this.parts.has(target)) out.push(target);
    }
    return out;
  }

  /** 패키지 루트 관계에서 메인 문서 파트를 찾는다. */
  mainDocumentPart(): string | null {
    const targets = this.relatedTargets('', 'officeDocument');
    return targets.length > 0 ? targets[0]! : null;
  }

  /** 메인 파트 경로로 포맷을 판별한다. */
  detectFormat(): DocumentFormat | null {
    const main = this.mainDocumentPart();
    const candidates: DocumentFormat[] = ['pptx', 'docx', 'xlsx'];
    for (const format of candidates) {
      const descriptor = FORMAT_DESCRIPTORS[format];
      if (main === descriptor.mainPart || this.parts.has(descriptor.mainPart)) return format;
    }
    return null;
  }

  rebuildContentTypes(): void {
    const original = this.parts.get(CONTENT_TYPES_PART);
    const next = original
      ? rebuildContentTypesXml(partText(original), this.contentTypes)
      : buildContentTypesXml(this.contentTypes);
    this.setXml(CONTENT_TYPES_PART, next);
  }

  entries(): ZipEntry[] {
    return [...this.parts.entries()].map(([name, data]) => ({ name, data }));
  }

  save(): Uint8Array {
    return zipParts(this.entries());
  }

  manifest(): PartRecord[] {
    return buildManifest(this.parts);
  }

  validate(): PackageValidation {
    return validatePackage(this);
  }
}

export interface PartRecord {
  partName: string;
  bytes: number;
  sha256: string;
  kind: 'xml' | 'binary';
}

export function buildManifest(parts: Map<string, Uint8Array>): PartRecord[] {
  return [...parts.entries()]
    .map(([partName, data]) => ({
      partName,
      bytes: data.length,
      sha256: sha256Hex(data),
      kind: isXmlPart(partName) ? ('xml' as const) : ('binary' as const),
    }))
    .sort((a, b) => (a.partName < b.partName ? -1 : a.partName > b.partName ? 1 : 0));
}

export interface ManifestDiff {
  added: string[];
  removed: string[];
  changed: string[];
  unchanged: string[];
  identicalPayload: boolean;
}

export function diffManifests(before: readonly PartRecord[], after: readonly PartRecord[]): ManifestDiff {
  const a = new Map(before.map((record) => [record.partName, record]));
  const b = new Map(after.map((record) => [record.partName, record]));
  const added = [...b.keys()].filter((name) => !a.has(name));
  const removed = [...a.keys()].filter((name) => !b.has(name));
  const changed: string[] = [];
  const unchanged: string[] = [];
  for (const [name, record] of a) {
    const other = b.get(name);
    if (!other) continue;
    if (other.sha256 === record.sha256) unchanged.push(name);
    else changed.push(name);
  }
  return {
    added,
    removed,
    changed,
    unchanged,
    identicalPayload: added.length === 0 && removed.length === 0 && changed.length === 0,
  };
}

export interface PackageValidation {
  ok: boolean;
  errors: string[];
  stats: {
    parts: number;
    xmlParts: number;
    binaryParts: number;
    relationships: number;
    externalRelationships: number;
    danglingRelationships: string[];
    partsWithoutContentType: string[];
    xmlNotWellFormed: string[];
  };
}

/** 편집 결과를 돌려주기 전에 반드시 통과해야 하는 구조 검증. */
export function validatePackage(pkg: OoxmlPackage): PackageValidation {
  const dangling: string[] = [];
  const badXml: string[] = [];
  let relationshipCount = 0;
  let externalCount = 0;

  for (const [source, rels] of pkg.relationships) {
    for (const rel of rels) {
      relationshipCount++;
      if (rel.targetMode === 'External') {
        externalCount++;
        continue;
      }
      const target = resolveTarget(source, rel);
      if (target !== null && !pkg.parts.has(target)) {
        dangling.push(`${source || '/'} → ${rel.id} → ${rel.target}`);
      }
    }
  }

  for (const [name, data] of pkg.parts) {
    if (isXmlPart(name)) {
      const result = xmlValidation(partText(data));
      if (!result.ok) badXml.push(`${name}: ${result.message}`);
    }
  }

  const missingContentType = partsWithoutContentType(pkg.contentTypes, pkg.parts.keys());
  const manifest = buildManifest(pkg.parts);
  const errors: string[] = [
    ...dangling.map((entry) => `DANGLING_RELATIONSHIP ${entry}`),
    ...missingContentType.map((part) => `MISSING_CONTENT_TYPE ${part}`),
    ...badXml.map((entry) => `MALFORMED_XML ${entry}`),
  ];

  return {
    ok: errors.length === 0,
    errors,
    stats: {
      parts: pkg.parts.size,
      xmlParts: manifest.filter((record) => record.kind === 'xml').length,
      binaryParts: manifest.filter((record) => record.kind === 'binary').length,
      relationships: relationshipCount,
      externalRelationships: externalCount,
      danglingRelationships: dangling,
      partsWithoutContentType: missingContentType,
      xmlNotWellFormed: badXml,
    },
  };
}

export { readRelationships, relsPartFor };
