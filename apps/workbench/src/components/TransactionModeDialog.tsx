import { useRef } from 'react';

import { useFocusTrap } from '../lib/use-focus-trap';

interface TransactionModeDialogProps {
  readonly fileName: string;
  /** 커밋/취소 명령이 도는 중 — 버튼을 잠근다. */
  readonly busy: boolean;
  /** 커밋/취소 실패 문구. 실패하면 다이얼로그를 닫지 않고 여기에 남긴다. */
  readonly error: string | null;
  readonly onCommit: () => void;
  readonly onAbort: () => void;
  readonly onCancel: () => void;
}

/**
 * 개발자 모드 → 일반 모드 전환 게이트 — WO-R10-HOTFIX-B-RC4-MODE (F3 재검증).
 *
 * 개발자 모드에서 연 Transaction이 남아 있는 채 일반 모드로 넘어가면 제어 버튼이 사라져
 * 편집이 갇히고 저장도 Guard에 막혔다. 전환 자체를 막고, **사용자가 직접 고른** 종료
 * (커밋 또는 시작 시점으로 되돌리기) 뒤에만 일반 모드로 넘어간다. 편집을 앱이 암묵적으로
 * 커밋하거나 버리지 않는다는 점이 이 다이얼로그의 요점이다.
 */
export function TransactionModeDialog({
  fileName,
  busy,
  error,
  onCommit,
  onAbort,
  onCancel,
}: TransactionModeDialogProps): React.JSX.Element {
  const dialogRef = useRef<HTMLDivElement>(null);
  // Esc는 취소(=개발자 모드 유지)와 같이 안전한 쪽으로 닫는다 — 편집을 건드리지 않는다.
  useFocusTrap(dialogRef, true, () => {
    if (!busy) onCancel();
  });
  return (
    <div className="guard" data-testid="mode-gate-root">
      <div
        className="guard__dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="mode-gate-title"
        aria-describedby="mode-gate-detail"
        data-testid="mode-gate-dialog"
        ref={dialogRef}
      >
        <h2 className="guard__title" id="mode-gate-title">
          편집을 마무리하고 일반 모드로 전환할까요?
        </h2>
        <p className="guard__detail" id="mode-gate-detail">
          <strong>{fileName}</strong>에 아직 마무리하지 않은 편집 묶음이 있습니다. 일반 모드로
          전환하기 전에 <strong>반영</strong>(커밋)하거나 <strong>되돌리기</strong>(시작 시점으로
          취소) 중 하나를 골라 주세요.
        </p>
        {error === null ? null : (
          <p className="guard__error" role="alert" data-testid="mode-gate-error">
            {error}
          </p>
        )}
        <div className="guard__actions">
          <button
            type="button"
            className="btn btn--accent"
            onClick={onCommit}
            disabled={busy}
            data-testid="mode-gate-commit"
          >
            {busy ? '처리 중…' : '반영하고 일반 모드로'}
          </button>
          <button
            type="button"
            className="btn btn--danger"
            onClick={onAbort}
            disabled={busy}
            data-testid="mode-gate-abort"
          >
            되돌리고 일반 모드로
          </button>
          <button
            type="button"
            className="btn"
            onClick={onCancel}
            disabled={busy}
            data-testid="mode-gate-cancel"
          >
            전환하지 않음
          </button>
        </div>
        <p className="guard__hint" data-testid="mode-gate-hint">
          편집 내용은 저절로 커밋되거나 버려지지 않습니다. 전환하지 않으면 개발자 모드에 그대로
          머물며 편집을 이어 갈 수 있습니다.
        </p>
      </div>
    </div>
  );
}
