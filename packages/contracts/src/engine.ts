/**
 * 엔진 표면 — 워크오더 2.2의 `OfficeEngine` 개념 예시를 실행 가능한 최소 계약으로 확정한 것.
 *
 * ```ts
 * const session = await pptxEngine.open(bytes);        // 열기
 * const inventory = session.inspect();                 // 조회
 * const result = await session.execute({               // 명령 실행
 *   functionId: 'pptx.text.set',
 *   request: { slideIndex: 1, paragraphIndex: 0, runIndex: 0, text: 'Hello' },
 * });
 * const out = await session.export();                  // 내보내기
 * ```
 *
 * `create`는 선택이다. 생성 라이브러리(pptxgenjs·docx)를 코어 번들에 끌어들이지 않기
 * 위해 생성 경로는 별도 엔트리(`@pkpilot0026/pptx/create`)로 분리했다(WO-0000A A007).
 * 생성 능력이 없는 엔진은 `create`를 아예 두지 않고 `Capability.creates: false`로 보고한다.
 */

import type { DocumentFormat } from './format.js';
import type {
  DocumentIdentity,
  DocumentRevision,
  ExecutionContext,
  ObjectIdentity,
} from './identity.js';
import type { HistoryOptions } from './transaction.js';
import type { PartInventoryEntry } from './part-store.js';
import type { ExecutionResult } from './result.js';
import type { UnsupportedFeatureReport } from './capability.js';

/** 열기 옵션 — 호출자가 문서 id를 발급한다. */
export interface DocumentOpenOptions {
  /** 호출자가 발급·영속하는 id. 없으면 엔진이 콘텐츠 해시로 유도한다. */
  documentId?: string;
  source?: DocumentIdentity['source'];
  /** `true`면 열 때 전체 패키지 구조 검증을 수행한다(기본 `true`). */
  validatePackage?: boolean;
}

/** 조회 결과의 객체 요약. 텍스트가 있는 객체는 `text`가 채워진다. */
export interface ObjectSummary {
  object: ObjectIdentity;
  text?: string;
  /**
   * Stable Object Reference(`pkref1:…`) — 같은 객체를 문자열 하나로 다시 지목한다.
   * WO-0002A A207. 참조는 문서 내용에 대한 주소이므로 리비전과 함께 검증해야 한다.
   */
  ref?: string;
  /** 포맷이 주는 추가 속성(표 크기, 그림 관계 id, 스타일 등). */
  attributes?: Readonly<Record<string, string | number | boolean | null>>;
}

export interface DocumentValidation {
  ok: boolean;
  errors: string[];
  /** 구조를 깨뜨리지 않는 경고(고아 Override 등). */
  warnings?: string[];
  stats: {
    parts: number;
    xmlParts: number;
    binaryParts: number;
    relationships: number;
    externalRelationships: number;
    danglingRelationships: string[];
    partsWithoutContentType: string[];
    xmlNotWellFormed: string[];
    /** 같은 관계 파트 안에서 Id가 중복된 항목. */
    duplicateRelationshipIds?: string[];
    /** `[Content_Types].xml`에는 있으나 대응 파트가 없는 Override. */
    orphanOverrides?: string[];
    /** 매크로(`vbaProject.bin`) 파트. 실행하지 않고 식별만 한다. */
    macroParts?: string[];
    /** 전자서명 파트(`_xmlsignatures/`). 편집하면 무효가 되므로 손대지 않고 식별만 한다. */
    signatureParts?: string[];
    /** 암호화된 OOXML(`EncryptedPackage`) 여부. */
    encrypted?: boolean;
  };
}

/** `inspect()`의 반환 — 문서·객체 인벤토리와 구조 검증 상태. */
export interface DocumentInventory {
  identity: DocumentIdentity;
  revision: DocumentRevision;
  format: DocumentFormat;
  parts: PartInventoryEntry[];
  objects: ObjectSummary[];
  validation: DocumentValidation;
  unsupported: UnsupportedFeatureReport[];
}

/** 실행 명령 — 함수 id로 디스패치한다. */
export interface OfficeCommand<Req = unknown> {
  functionId: string;
  request: Req;
  /** 객체·문서 단위 낙관적 잠금. 값이 다르면 `STALE_REVISION`. */
  expectedRevision?: string;
  /** R1.1 선택 히스토리 힌트(라벨·병합 키·대상 ref·체인 끊기). 없으면 v1.0.0 동등. */
  history?: HistoryOptions;
}

/** 열린 문서 하나를 다루는 세션. 워크벤치의 탭 하나가 이 객체 하나다. */
export interface DocumentSession {
  readonly identity: DocumentIdentity;
  readonly revision: DocumentRevision;
  readonly format: DocumentFormat;
  /** OPC 계층 문맥. 어댑터가 하위 엔진에 넘긴다. */
  context(): ExecutionContext;
  inspect(): DocumentInventory;
  execute<Res = unknown>(command: OfficeCommand): Promise<ExecutionResult<Res>>;
  export(): Promise<Uint8Array>;
}

export interface DocumentCreateSpec {
  /** 생성 시 사용할 제목 등 포맷별 힌트. 스키마는 각 생성 엔트리가 소유한다. */
  title?: string;
}

export interface OfficeEngine {
  readonly format: DocumentFormat;
  readonly contractVersion: string;
  open(input: Uint8Array, options?: DocumentOpenOptions): Promise<DocumentSession>;
  /** 생성 경로가 분리된 엔진은 이 메서드를 두지 않는다. */
  create?(spec?: DocumentCreateSpec): Promise<DocumentSession>;
}
