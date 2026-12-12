interface SaveAlertProps {
  readonly message: string;
  /** 무슨 일이 있었고 무엇이 남아 있는지 한 줄로 덧붙인다. */
  readonly detail?: string;
  readonly retrying: boolean;
  readonly onRetry: () => void;
  readonly onDismiss: () => void;
}

/**
 * 저장 실패 배너 (WO-UI-0001 §5, C02).
 *
 * 상태바 알림(`status-notice`)은 6·12초 뒤 사라진다. 저장 실패는 그렇게 사라지면 안 되므로
 * **자동 소멸하지 않는** 별도 배너로 띄우고, 사용자가 바로 다시 시도할 수 있는 버튼을 둔다.
 * 사용자가 닫거나 저장이 성공할 때만 사라진다.
 */
export function SaveAlert({
  message,
  detail,
  retrying,
  onRetry,
  onDismiss,
}: SaveAlertProps): React.JSX.Element {
  return (
    <aside
      className="save-alert"
      role="alert"
      aria-live="assertive"
      data-testid="save-error-banner"
    >
      <span className="save-alert__icon" aria-hidden="true">
        !
      </span>
      <div className="save-alert__body">
        <p className="save-alert__message" data-testid="save-error-message">
          {message}
        </p>
        <p className="save-alert__detail">
          {detail ?? '자동으로 사라지지 않습니다. 변경사항은 그대로 남아 있습니다.'}
        </p>
      </div>
      <button
        type="button"
        className="btn btn--tiny btn--accent"
        onClick={onRetry}
        disabled={retrying}
        data-testid="save-retry"
      >
        {retrying ? '저장 중…' : '다시 시도'}
      </button>
      <button
        type="button"
        className="btn btn--tiny"
        onClick={onDismiss}
        aria-label="저장 실패 알림 닫기"
        data-testid="save-alert-dismiss"
      >
        닫기
      </button>
    </aside>
  );
}
