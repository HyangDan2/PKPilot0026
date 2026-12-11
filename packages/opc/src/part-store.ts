/**
 * `PackagePartStore` — 계약 `PartStore`의 OPC 구현.
 *
 * 엔진(pptx·docx)과, 앞으로 B의 xlsx 엔진이 **같은 객체**를 문맥으로 받는다.
 * 모든 메서드가 비동기인 이유는 계약이 런타임 무관이기 때문이다(브라우저에서는 IndexedDB,
 * 데스크톱에서는 파일이 뒤에 있을 수 있다). 이 구현은 메모리 위에서 즉시 해결된다.
 */

import type {
  PartStore,
  RelationshipView,
} from '@pkpilot0026/contracts';
import { sha256Hex } from '@pkpilot0026/core';

import { PackageError } from './errors.js';
import { OoxmlPackage, buildManifest, diffManifests, validatePackage, type ManifestDiff, type PackageValidation, type PartRecord } from './package.js';

export class PackagePartStore implements PartStore {
  private readonly pkg: OoxmlPackage;
  private readonly manifestAtOpen: PartRecord[] | null;

  constructor(pkg: OoxmlPackage, options: { recordBaseline?: boolean } = {}) {
    this.pkg = pkg;
    this.manifestAtOpen = options.recordBaseline === false ? null : buildManifest(pkg.parts);
  }

  get package(): OoxmlPackage {
    return this.pkg;
  }

  async listParts(): Promise<string[]> {
    return [...this.pkg.parts.keys()];
  }

  async hasPart(name: string): Promise<boolean> {
    return this.pkg.has(name);
  }

  async readPart(name: string): Promise<Uint8Array> {
    const data = this.pkg.parts.get(name);
    if (!data) throw new PackageError('PART_NOT_FOUND', `${name} 파트가 없다`, { partName: name });
    return data;
  }

  async writePart(name: string, data: Uint8Array): Promise<void> {
    this.pkg.parts.set(name, data);
    this.pkg.refreshRelationships();
  }

  async deletePart(name: string): Promise<void> {
    this.pkg.removePart(name);
    this.pkg.refreshRelationships();
  }

  async relationshipsOf(partName: string): Promise<RelationshipView[]> {
    return this.pkg.relationshipsOf(partName);
  }

  async contentTypesOf(partName: string): Promise<string | null> {
    return this.pkg.contentTypeOf(partName);
  }

  async partDigest(name: string): Promise<string> {
    return sha256Hex(await this.readPart(name));
  }

  async toPackage(): Promise<Uint8Array> {
    return this.pkg.save();
  }

  /** 열 때의 파트 매니페스트와 지금을 비교한다 — `meta.changedParts`의 유일한 원천. */
  diffSinceOpen(): ManifestDiff {
    const before = this.manifestAtOpen ?? [];
    return diffManifests(before, buildManifest(this.pkg.parts));
  }

  validate(): PackageValidation {
    return validatePackage(this.pkg);
  }

  /** 배치·트랜잭션 롤백용 스냅샷. 파트 배열은 불변이므로 얕은 복사로 충분하다. */
  snapshot(): Map<string, Uint8Array> {
    return new Map(this.pkg.parts);
  }

  restore(snapshot: Map<string, Uint8Array>): void {
    this.pkg.parts.clear();
    for (const [name, data] of snapshot) this.pkg.parts.set(name, data);
    this.pkg.refreshRelationships();
  }
}
