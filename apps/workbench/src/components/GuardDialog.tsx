import { useRef } from 'react';

import { GUARD_ACTION_LABEL } from '../lib/document-guard';
import type { GuardActionKind } from '../lib/document-guard';
import { useFocusTrap } from '../lib/use-focus-trap';

interface GuardDialogProps {
  readonly action: GuardActionKind;
  readonly fileName: string;
  /** 저장 시도 중 — 버튼을 잠그고 진행 상태를 보여 준다. */
  readonly saving: boolean;
  /** 저장 실패·취소 문구. 실패하면 다이얼로그를 닫지 않고 여기 남긴다(요구사항 3). */
  readonly error: string | null;
  readonly onSave: () => void;
  readonly onDiscard: () => void;
  readonly onCancel: () => void;
}

/**
 * 공통 Document Guard의 3-way 확인 (WO-UI-0001 §2).
 *
 * 저장 후 진행 / 변경사항 버리고 진행 / 취소. 저장이 실패하거나 사용자가 저장 대화상자를
 * 닫으면 **여기 남아** 문서와 변경사항을 건드리지 않는다.
 */
export function GuardDialog({
  action,
  fileName,
  saving,
  error,
  onSave,
  onDiscard,
  onCancel,
}: GuardDialogProps): React.JSX.Element {
  const actionLabel = GUARD_ACTION_LABEL[action];
  const dialogRef = useRef<HTMLDivElement>(null);
  // 모달 포커스 트랩 — Tab이 배경으로 빠져나가지 않고, Esc는 취소와 같이 안전한 쪽으로 닫힌다.
  useFocusTrap(dialogRef, true, () => {
    if (!saving) onCancel();
  });
  return (
    <div className="guard" data-testid="guard-dialog-root">
      <div
        className="guard__dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="guard-title"
        aria-describedby="guard-detail"
        data-testid="guard-dialog"
        data-action={action}
        ref={dialogRef}
      >
        <h2 className="guard__title" id="guard-title">
          변경사항을 저장할까요?
        </h2>
        <p className="guard__detail" id="guard-detail">
          <strong>{fileName}</strong>에 저장하지 않은 편집이 있습니다. <strong>{actionLabel}</strong>하면
          지금 변경사항은 사라집니다.
        </p>
        {error === null ? null : (
          <p className="guard__error" role="alert" data-testid="guard-error">
            {error}
          </p>
        )}
        <div className="guard__actions">
          <button
            type="button"
            className="btn btn--accent"
            onClick={onSave}
            disabled={saving}
            data-testid="guard-save"
          >
            {saving ? '저장 중…' : '저장 후 계속'}
          </button>
          <button
            type="button"
            className="btn btn--danger"
            onClick={onDiscard}
            disabled={saving}
            data-testid="guard-discard"
          >
            저장 안 함
          </button>
          <button type="button" className="btn" onClick={onCancel} disabled={saving} data-testid="guard-cancel">
            취소
          </button>
        </div>
        <p className="guard__hint" data-testid="guard-hint">
          취소를 누르면 문서와 변경사항이 그대로 남습니다. 저장이 실패해도 이 화면에서 다시 시도할 수
          있습니다.
        </p>
      </div>
    </div>
  );
}
