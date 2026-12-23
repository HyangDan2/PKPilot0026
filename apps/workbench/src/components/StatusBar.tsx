import { cellAddress } from '@pkpilot0026/xlsx';

import type { Notice, Selection } from '../App';
import type { UiMode } from '../lib/ui-mode';

interface StatusBarProps {
  readonly sheetName: string;
  readonly selection: Selection;
  readonly sheetIndex: number;
  readonly sheetCount: number;
  /** "100%" 또는 "맞춤" — 화면 맞춤 상태를 그대로 알린다. */
  readonly zoomLabel: string;
  readonly fileName: string;
  readonly dirty: boolean;
  readonly saving?: boolean;
  readonly saveError?: boolean;
  readonly notice: Notice | null;
  /** XLSX 화면에서만 셀 주소를 보여 준다. */
  readonly showCell?: boolean;
  readonly mode?: UiMode;
  /** 구역 단위 이름 — XLSX는 '시트', PPTX는 '슬라이드', DOCX는 '구역'. */
  readonly unitLabel?: string;
}

/**
 * 상태바 (WO-UI-0001 Phase 2 요구사항 6).
 *
 * 저장 상태 · 문서 · 시트/페이지 · 선택 셀 · 알림 · 확대를 한 줄에 담는다. 개발자 내부
 * 정보(빌드·WO 표기)는 개발자 모드에서만 덧붙인다.
 */
export function StatusBar({
  sheetName,
  selection,
  sheetIndex,
  sheetCount,
  zoomLabel,
  fileName,
  dirty,
  saving = false,
  saveError = false,
  notice,
  showCell = true,
  mode = 'standard',
  unitLabel = '시트',
}: StatusBarProps): React.JSX.Element {
  const saveState = saving ? '저장 중…' : saveError ? '저장 실패' : dirty ? '편집됨' : '저장됨';
  return (
    <footer className="status" data-testid="status-bar">
      <span className="status__item" data-testid="status-save" data-state={saving ? 'saving' : saveError ? 'error' : dirty ? 'dirty' : 'saved'}>
        <span className={`status__dot${dirty ? ' status__dot--dirty' : ''}${saveError ? ' status__dot--error' : ''}`} aria-hidden="true" />
        <span className="status__strong">{saveState}</span>
      </span>
      <span className="status__item status__item--file" title={fileName}>
        <span className="status__strong">{fileName}</span>
      </span>
      <span className="status__item">
        {sheetName}
        <span>
          {unitLabel} {sheetIndex + 1}/{sheetCount}
        </span>
      </span>
      {showCell ? (
        <span className="status__item status__item--hide-sm">
          셀 <span className="status__strong">{cellAddress(selection.row, selection.column)}</span>
        </span>
      ) : null}
      <span className="status__spacer" />
      {notice === null ? null : (
        <span
          className={`status__item status__notice${notice.kind === 'error' ? ' status__notice--error' : notice.kind === 'warn' ? ' status__notice--warn' : ''}`}
          data-testid="status-notice"
          data-kind={notice.kind}
          role="status"
          title={notice.text}
        >
          {notice.text}
        </span>
      )}
      <span className="status__item" data-testid="status-zoom">확대 {zoomLabel}</span>
      {mode === 'developer' ? <span className="status__item status__item--hide-sm">Office Standalone R1.0 · WO-0005B</span> : null}
    </footer>
  );
}
