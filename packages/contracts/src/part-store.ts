/**
 * `PartStore` — OPC 패키지를 파트 단위로 다루는 공용 저장소 계약.
 *
 * pptx·docx 엔진과 Pickle B의 xlsx 엔진이 **같은 타입**을 쓴다(CC-08).
 * 구현은 `packages/opc`의 `PackagePartStore`이며, 이 인터페이스는 순수 타입이다.
 *
 * 규칙:
 *  - 파트 이름은 ZIP 엔트리 이름과 같다(`[Content_Types].xml` 포함, 선행 `/` 없음).
 *  - 쓰지 않은 파트는 바이트 그대로 남는다. `deletePart`는 명시적 요청에서만 쓴다.
 *  - 구현은 원본 바이트를 디코드/재인코딩하지 않는다.
 */

export interface RelationshipView {
  id: string;
  type: string;
  target: string;
  targetMode: 'Internal' | 'External';
}

export interface PartStore {
  /** 파트 이름 목록(ZIP 중앙 디렉터리 순서). */
  listParts(): Promise<string[]>;
  hasPart(name: string): Promise<boolean>;
  readPart(name: string): Promise<Uint8Array>;
  writePart(name: string, data: Uint8Array): Promise<void>;
  deletePart(name: string): Promise<void>;
  /** 파트의 관계 목록. `''`는 패키지 루트(`_rels/.rels`)다. */
  relationshipsOf(partName: string): Promise<RelationshipView[]>;
  /** 파트의 콘텐츠 타입. Override → Default 순으로 해석한다. */
  contentTypesOf(partName: string): Promise<string | null>;
  /** 파트 이름 → 현재 바이트의 SHA-256(hex). 변경 감지의 단일 기준. */
  partDigest(name: string): Promise<string>;
  /** 현재 저장소 전체를 OPC ZIP으로 직렬화한다. */
  toPackage(): Promise<Uint8Array>;
}

/** 파트 목록·해시만 필요한 곳(감사·매니페스트)을 위한 읽기 전용 뷰. */
export interface PartInventoryEntry {
  partName: string;
  bytes: number;
  sha256: string;
  kind: 'xml' | 'binary';
}
