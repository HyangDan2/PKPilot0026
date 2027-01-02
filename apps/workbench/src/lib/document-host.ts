/**
 * 화면에 열린 문서를 앱 밖의 기능(에이전트 창)에 넘기는 연결부.
 *
 * App은 이 모양의 객체를 `hostRef`에 채워 줄 뿐, 누가 쓰는지 모른다. `hostRef`를 넘기지 않으면
 * (GitHub Pages·데스크톱 진입점) 아무 일도 하지 않는다. 변경은 App의 편집 경로를 지나므로
 * 화면 갱신·실행 취소·저장 표시가 사용자의 편집과 똑같이 동작한다.
 */
import type { ExecutionResult, RasterMediaPartView } from '@pkpilot0026/contracts';

import type { OfficeDocument } from './office';
import type { OfficeOp, OfficeOpsOutcome } from './office-edit';

export interface HostDocument {
  readonly kind: 'docx' | 'pptx' | 'xlsx';
  readonly fileName: string;
  revision(): string;
  execute(functionId: string, request: unknown): Promise<ExecutionResult<unknown>>;
  /** 읽기 전용 래스터 미디어 파트 조회(XLSX·DOCX·PPTX 공통). */
  readMediaPart?(partName: string): Promise<ExecutionResult<RasterMediaPartView>>;
  /** PPTX·DOCX의 화면 모델 — 표 셀 글자를 읽는 데 쓴다. */
  readonly office?: OfficeDocument;
}

export interface DocumentHost {
  /** 화면에 열린 문서. 없으면 null. */
  active(): Promise<HostDocument | null>;
  /** 변경 목록을 순서대로, 전부 아니면 전무로 적용한다. 실행 취소 1단계가 된다. */
  apply(ops: readonly OfficeOp[], expectedRevision: string): Promise<OfficeOpsOutcome>;
  /** 현재 열린 문서의 직렬화된 바이트를 내보낸다. 열린 문서가 없으면 null. */
  exportActiveBytes?(): Promise<{ fileName: string; bytes: Uint8Array } | null>;
  /** 바이트 배열로 전달된 문서를 워크벤치 캔버스에 연다. */
  openBytes?(fileName: string, bytes: Uint8Array): Promise<void>;
}

export interface DocumentHostRef {
  current: DocumentHost | null;
}
