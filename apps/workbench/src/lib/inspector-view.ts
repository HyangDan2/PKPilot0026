/**
 * 워크벤치 공통 검사기·내보내기 표시 모델.
 */
import type { CapabilityView, InspectorModel, InspectorRow } from './inspect';

export interface ExportDiffView {
  readonly path: string;
  readonly expected: string;
  readonly actual: string;
}

export interface ExportView {
  readonly fileName: string;
  readonly byteLength: number;
  readonly durationMs: number;
  readonly verified: boolean;
  readonly diffs: readonly ExportDiffView[];
  readonly partNames: readonly string[];
  readonly warnings: readonly string[];
  /** 패키지 증분 저장에서 원본 바이트를 지킨 시트 파트. */
  readonly preservedSheetParts?: readonly string[];
  /** 다시 쓴 시트 파트. */
  readonly rewrittenParts?: readonly string[];
  readonly stylesPatched?: boolean;
  /** 새로 만든/지운 파트. */
  readonly createdParts?: readonly string[];
  readonly removedParts?: readonly string[];
}

export interface EngineView {
  readonly name: string;
  readonly detail: string;
  readonly capabilities: readonly CapabilityView[];
}

export interface GateView {
  readonly id: string;
  readonly label: string;
  readonly state: 'PASS' | 'BLOCKED';
}

export interface InspectorPanelProps {
  readonly model: InspectorModel;
  readonly engine?: EngineView;
  readonly exportView: ExportView | null;
  readonly gates?: readonly GateView[];
}

export function rowsOf(model: InspectorModel): readonly InspectorRow[] {
  return model.rows;
}
