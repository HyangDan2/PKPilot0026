/**
 * XLSX Web Worker 프로토콜 (B405).
 *
 * 메인 스레드와 워커가 같은 타입을 쓴다. `Workbook`은 순수 JSON이고,
 * `WorkbookPackage`는 `Map`·`Uint8Array`를 갖기 때문에 구조화 복제 가능한 평면 형태로 바꾼다.
 */
import type {
  CommandArtifact,
  CommandResult,
  StructureOp,
  Workbook,
  WorkbookPackage,
} from '@pkpilot0026/xlsx';

export interface PortEntry {
  readonly name: string;
  readonly data: Uint8Array;
}

export interface PortSheetPart {
  readonly name: string;
  readonly partName: string;
  readonly sheetId: number;
  readonly rId: string;
  readonly state?: string;
}

export interface PortPackage {
  readonly bytes: Uint8Array;
  readonly fileName: string;
  readonly mainPart: string;
  readonly entries: PortEntry[];
  readonly sheetParts: PortSheetPart[];
  readonly created: [string, Uint8Array][];
  readonly patched: [string, Uint8Array][];
  readonly removed: string[];
  readonly baseFingerprints: [string, string][];
  readonly warnings: string[];
}

export interface PortWorkbookOpen {
  readonly workbook: Workbook;
  readonly package: PortPackage;
  readonly probe: { readonly format: string; readonly mainPart: string | null; readonly contentType: string | null };
  readonly byteLength: number;
  readonly durationMs: number;
  readonly packageWarning: string;
}

export interface PortCommandOutcome {
  readonly result: CommandResult;
  readonly artifacts: CommandArtifact[];
  readonly structure?: StructureOp;
  readonly workbook?: Workbook;
  readonly package?: PortPackage;
}

export type WorkerRequestInput =
  | { readonly kind: 'open'; readonly bytes: Uint8Array; readonly fileName: string }
  | {
      readonly kind: 'export';
      readonly workbook: Workbook;
      readonly pkg: PortPackage;
      readonly fileName: string;
      readonly currentSheet: string;
    };

export type WorkerRequest = WorkerRequestInput & { readonly id: number };

export type WorkerResponse =
  | { readonly id: number; readonly kind: 'open'; readonly ok: true; readonly value: PortWorkbookOpen }
  | { readonly id: number; readonly kind: 'open'; readonly ok: false; readonly error: { code: string; message: string } }
  | { readonly id: number; readonly kind: 'export'; readonly ok: true; readonly value: PortCommandOutcome }
  | { readonly id: number; readonly kind: 'export'; readonly ok: false; readonly error: { code: string; message: string } };

export function toPortPackage(pkg: WorkbookPackage): PortPackage {
  return {
    bytes: pkg.bytes,
    fileName: pkg.fileName,
    mainPart: pkg.mainPart,
    entries: pkg.entries.map((entry) => ({ name: entry.name, data: entry.data })),
    sheetParts: pkg.sheetParts.map((ref) => ({ ...ref })),
    created: [...pkg.created.entries()],
    patched: [...pkg.patched.entries()],
    removed: [...pkg.removed],
    baseFingerprints: [...pkg.baseFingerprints.entries()],
    warnings: [...pkg.warnings],
  };
}

export function fromPortPackage(port: PortPackage): WorkbookPackage {
  return {
    bytes: port.bytes,
    fileName: port.fileName,
    mainPart: port.mainPart,
    entries: port.entries,
    sheetParts: port.sheetParts,
    created: new Map(port.created),
    patched: new Map(port.patched),
    removed: port.removed,
    baseFingerprints: new Map(port.baseFingerprints),
    warnings: port.warnings,
  };
}
