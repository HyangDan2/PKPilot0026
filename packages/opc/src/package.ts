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
  RELS_CONTENT_TYPE,
  addRelationshipXml,
  emptyRelationshipsXml,
  hasRelationshipsRoot,
  nextRelationshipId,
  readAllRelationships,
  readRelationships,
  relsPartFor,
  removeRelationshipXml,
  resolveTarget,
  type Relationship,
} from './relationships.js';
import { isXmlPart, partText, textBytes, unzipMap, zipParts, type ZipEntry } from './zip.js';
import { scanXmlResources, xmlValidation } from './xml.js';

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

    const parts = unzipMap(bytes, limits);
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
    if (contentType) this.ensureContentType(name, contentType);
  }

  /**
   * 파트의 콘텐츠 타입을 보장한다. 이미 같은 타입이면 `[Content_Types].xml`을 다시 쓰지
   * 않는다(불필요한 changed part를 만들지 않는다).
   */
  ensureContentType(partName: string, mediaType: string): boolean {
    if (contentTypeOf(this.contentTypes, partName) === mediaType) return false;
    this.contentTypes.overrides.set(`/${partName}`, mediaType);
    this.rebuildContentTypes();
    return true;
  }

  /** 확장자 기본 타입을 등록한다. 없을 때만 `[Content_Types].xml`을 쓴다. */
  registerDefault(extension: string, mediaType: string): boolean {
    const key = extension.replace(/^\./, '').toLowerCase();
    if (this.contentTypes.defaults.get(key) === mediaType) return false;
    this.contentTypes.defaults.set(key, mediaType);
    this.rebuildContentTypes();
    return true;
  }

  /** 파트의 관계 파트 이름. 없으면 새로 만들 이름을 돌려준다. */
  relationshipsPartOf(sourcePart: string): string {
    return relsPartFor(sourcePart);
  }

  /**
   * 관계를 추가한다. 관계 파트가 없으면 만든다. 기존 Relationship 요소의 바이트는
   * 그대로 두고 새 요소만 `</Relationships>` 앞에 삽입한다.
   */
  addRelationship(
    sourcePart: string,
    input: { type: string; target: string; targetMode?: 'Internal' | 'External'; id?: string },
  ): Relationship {
    const relsPart = relsPartFor(sourcePart);
    if (!this.parts.has(relsPart)) this.registerDefault('rels', RELS_CONTENT_TYPE);
    const xml = this.parts.has(relsPart) ? this.xml(relsPart) : emptyRelationshipsXml();
    if (!hasRelationshipsRoot(xml)) {
      throw new PackageError('INVALID_PACKAGE', `${relsPart}에 Relationships 루트가 없다`, { partName: relsPart });
    }
    const existing = readRelationships(this.parts, relsPart);
    const rel: Relationship = {
      id: input.id ?? nextRelationshipId(existing),
      type: input.type,
      target: input.target,
      targetMode: input.targetMode ?? 'Internal',
    };
    let next: string;
    try {
      next = addRelationshipXml(xml, rel);
    } catch (error) {
      throw new PackageError('INVALID_REQUEST', error instanceof Error ? error.message : String(error), {
        partName: relsPart,
      });
    }
    this.setXml(relsPart, next);
    this.refreshRelationships();
    return rel;
  }

  /** 관계 하나를 제거한다. 다른 요소는 바이트 그대로 남는다. */
  removeRelationship(sourcePart: string, id: string): boolean {
    const relsPart = relsPartFor(sourcePart);
    if (!this.parts.has(relsPart)) return false;
    const result = removeRelationshipXml(this.xml(relsPart), id);
    if (!result.removed) return false;
    this.setXml(relsPart, result.xml);
    this.refreshRelationships();
    return true;
  }

  /** 이 파트를 가리키는 관계를 모두 제거한다(파트 삭제 전 정합성 유지). */
  removeIncomingRelationships(targetPart: string): number {
    let removed = 0;
    for (const [source, rels] of [...this.relationships.entries()]) {
      for (const rel of rels) {
        if (rel.targetMode === 'External') continue;
        if (resolveTarget(source, rel) !== targetPart) continue;
        if (this.removeRelationship(source, rel.id)) removed += 1;
      }
    }
    return removed;
  }

  removePart(name: string): void {
    this.parts.delete(name);
    this.contentTypes.overrides.delete(`/${name}`);
    this.relationships.delete(name);
    this.parts.delete(relsPartFor(name));
    this.removeIncomingRelationships(name);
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

  /** `[Content_Types].xml`을 다시 해석한다(스냅샷 복원 뒤 캐시 정합성). */
  refreshContentTypes(): void {
    const parsed = parseContentTypes(this.parts.get(CONTENT_TYPES_PART));
    this.contentTypes.defaults.clear();
    for (const [key, value] of parsed.defaults) this.contentTypes.defaults.set(key, value);
    this.contentTypes.overrides.clear();
    for (const [key, value] of parsed.overrides) this.contentTypes.overrides.set(key, value);
  }

  /** 파트 맵을 되돌린 뒤 모든 인덱스를 다시 읽는다(커널 롤백 훅). */
  reindex(): void {
    this.refreshContentTypes();
    this.refreshRelationships();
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
  /** 구조를 깨뜨리지는 않지만 고쳐야 할 항목(예: pptxgenjs가 남기는 고아 Override). */
  warnings: string[];
  stats: {
    parts: number;
    xmlParts: number;
    binaryParts: number;
    relationships: number;
    externalRelationships: number;
    danglingRelationships: string[];
    partsWithoutContentType: string[];
    xmlNotWellFormed: string[];
    duplicateRelationshipIds: string[];
    orphanOverrides: string[];
    macroParts: string[];
    /** 전자서명 파트(`_xmlsignatures/`) — 편집 시 무효화되므로 식별만 한다. */
    signatureParts: string[];
    encrypted: boolean;
  };
}

/** 편집 결과를 돌려주기 전에 반드시 통과해야 하는 구조 검증. */
export function validatePackage(pkg: OoxmlPackage): PackageValidation {
  const dangling: string[] = [];
  const badXml: string[] = [];
  const unsafeXml: string[] = [];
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

  let xmlParts = 0;
  let binaryParts = 0;
  for (const [name, data] of pkg.parts) {
    if (isXmlPart(name)) {
      xmlParts += 1;
      const text = partText(data);
      const result = xmlValidation(text);
      if (!result.ok) badXml.push(`${name}: ${result.message}`);
      for (const violation of scanXmlResources(text)) {
        unsafeXml.push(`${name}: ${violation.kind} — ${violation.message}`);
      }
    } else {
      binaryParts += 1;
    }
  }

  const duplicateRelationshipIds = findDuplicateRelationshipIds(pkg.parts);
  const missingContentType = partsWithoutContentType(pkg.contentTypes, pkg.parts.keys());
  const orphanOverrides = [...pkg.contentTypes.overrides.keys()]
    .filter((partName) => !pkg.parts.has(partName.replace(/^\//, '')))
    .sort();
  const macroParts = [...pkg.parts.keys()].filter((name) => name.toLowerCase().endsWith('vbaproject.bin'));
  const signatureParts = [...pkg.parts.keys()].filter((name) =>
    name.toLowerCase().startsWith('_xmlsignatures/'),
  );
  const encrypted = pkg.parts.has('EncryptedPackage') || pkg.parts.has('EncryptionInfo');
  // D-8 — 검증은 통계용 종류 수만 필요하다. 전 파트 SHA-256(buildManifest)을 다시 계산하지 않는다.
  const errors: string[] = [
    ...dangling.map((entry) => `DANGLING_RELATIONSHIP ${entry}`),
    ...missingContentType.map((part) => `MISSING_CONTENT_TYPE ${part}`),
    ...badXml.map((entry) => `MALFORMED_XML ${entry}`),
    ...unsafeXml.map((entry) => `UNSAFE_XML ${entry}`),
    ...duplicateRelationshipIds.map((entry) => `DUPLICATE_RELATIONSHIP_ID ${entry}`),
  ];
  // 고아 Override는 스펙 위반이지만 실제 생성 라이브러리(pptxgenjs)가 남기고 Office도 연다.
  // 구조 오류로 올리면 정상 문서를 거부하게 되므로 경고로 보고한다.
  const warnings: string[] = orphanOverrides.map((part) => `ORPHAN_CONTENT_TYPE_OVERRIDE ${part}`);

  return {
    ok: errors.length === 0,
    errors,
    warnings,
    stats: {
      parts: pkg.parts.size,
      xmlParts,
      binaryParts,
      relationships: relationshipCount,
      externalRelationships: externalCount,
      danglingRelationships: dangling,
      partsWithoutContentType: missingContentType,
      xmlNotWellFormed: badXml,
      duplicateRelationshipIds,
      orphanOverrides,
      macroParts,
      signatureParts,
      encrypted,
    },
  };
}

/** 관계 파트 안에서 Id가 중복된 항목 — OPC 위반이며 참조 해석이 불가능해진다. */
export function findDuplicateRelationshipIds(parts: Map<string, Uint8Array>): string[] {
  const duplicates: string[] = [];
  for (const [name, data] of parts) {
    if (!name.endsWith('.rels') || !name.includes('_rels/')) continue;
    const counts = new Map<string, number>();
    for (const tag of partText(data).matchAll(/<Relationship\b[^>]*\/?>/g)) {
      const id = /\bId="([^"]*)"/.exec(tag[0])?.[1];
      if (!id) continue;
      counts.set(id, (counts.get(id) ?? 0) + 1);
    }
    for (const [id, count] of counts) if (count > 1) duplicates.push(`${name}#${id}×${count}`);
  }
  return duplicates;
}

export { readRelationships, relsPartFor };
