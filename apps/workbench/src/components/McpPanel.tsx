import { useCallback, useEffect, useRef, useState, useSyncExternalStore } from 'react';

// 패널과 함께 지연 로딩되는 전용 스타일 — 꺼진 Workbench의 기본 CSS를 늘리지 않는다.
import '../styles/mcp-panel.css';

import {
  MCP_OFFICE_MODULE_VERSION,
  describeMcpError,
  describeMcpErrorDetails,
  type McpManifestSummary,
  type McpPermission,
  type McpRegisterFileRequest,
  type McpToolCallResult,
} from '../lib/mcp/contract';
import {
  CONNECTION_PHASE_LABEL,
  MODULE_STATE_LABEL,
  McpIntegrationController,
} from '../lib/mcp/controller';
import { resolveMcpHostBridge } from '../lib/mcp/host';
import { loadOfficeMcpManifest } from '../lib/mcp/manifest';
import { formatBytes } from '../lib/format';
import { useFocusTrap } from '../lib/use-focus-trap';
import { Icon } from './Icon';

interface McpPanelProps {
  /** 현재 열린 문서(없으면 null) — 세션 파일 등록 후보. */
  readonly currentFile: McpRegisterFileRequest | null;
  readonly onClose: () => void;
}

const PERMISSION_LABEL: Readonly<Record<McpPermission, string>> = {
  allow: '허용(allow)',
  ask: '승인(ask)',
  deny: '거부(deny)',
};

function prettyJson(value: unknown): string {
  try {
    return JSON.stringify(value, null, 2) ?? String(value);
  } catch {
    return String(value);
  }
}

function summarizeResult(result: McpToolCallResult): string {
  if (!result.ok) return '';
  const structured = result.structuredContent ?? {};
  const meta = (structured['meta'] ?? {}) as Record<string, unknown>;
  const saved = (structured['saved'] ?? {}) as Record<string, unknown>;
  const document = (structured['document'] ?? {}) as Record<string, unknown>;
  const lines: string[] = [];
  if (typeof meta['revisionAfter'] === 'string') lines.push(`revisionBefore: ${String(meta['revisionBefore'] ?? '—')}`);
  if (typeof meta['revisionAfter'] === 'string') lines.push(`revisionAfter: ${String(meta['revisionAfter'])}`);
  if (Array.isArray(meta['changedParts'])) lines.push(`changedParts: ${(meta['changedParts'] as string[]).join(', ')}`);
  if (typeof saved['revision'] === 'string') lines.push(`saved.revision: ${String(saved['revision'])}`);
  if (typeof saved['sha256'] === 'string') lines.push(`saved.sha256: ${String(saved['sha256'])}`);
  if (typeof document['documentId'] === 'string') lines.push(`documentId: ${String(document['documentId'])}`);
  if (typeof document['revision'] === 'string') lines.push(`document.revision: ${String(document['revision'])}`);
  if (structured['value'] !== undefined) {
    lines.push(`value: ${JSON.stringify(structured['value']).slice(0, 500)}`);
  }
  if (lines.length === 0) return JSON.stringify(structured).slice(0, 600);
  return lines.join('\n');
}

/**
 * MCP 연동 (선택 모듈) 설정 패널 — WO-PK0026-R20-0001 B 범위 + P1-1.
 *
 * - 기본은 꺼짐. 꺼짐 상태의 Workbench는 MCP·네트워크 없이 R1.3과 똑같이 동작한다.
 * - 도구 manifest/권한 요약은 A 정본(`office-mcp-module registry`) 데이터라 브라우저 단독
 *   빌드에서도 보인다.
 * - 모듈 등록/해제·기동/정지·연결/재연결/해제/취소·허용 파일 등록/해제·도구 호출·승인 UI는
 *   **네이티브 호스트 브리지가 있을 때만** 동작한다. 브라우저 단독 빌드에서는 안내만 보여 주고
 *   어떤 실행도 시도하지 않는다(`NATIVE_HOST_REQUIRED`).
 * - R2.0 P1-1: 브리지는 `resolveMcpHostBridge()`가 실제 제공자(Tauri IPC transport → 호스트
 *   sidecar → 실제 MCP child process) 또는 테스트 하네스 transport로 만든다.
 */
export function McpPanel({ currentFile, onClose }: McpPanelProps): React.JSX.Element {
  const [controller, setController] = useState<McpIntegrationController | null>(null);

  useEffect(() => {
    let alive = true;
    let created: McpIntegrationController | null = null;
    void resolveMcpHostBridge().then((bridge) => {
      if (!alive) return;
      created = new McpIntegrationController({ bridge });
      setController(created);
    });
    return () => {
      alive = false;
      created?.dispose();
    };
  }, []);

  if (controller === null) {
    return (
      <div className="guard" data-testid="mcp-panel-root">
        <div
          className="guard__dialog mcp-dialog"
          role="dialog"
          aria-modal="true"
          aria-labelledby="mcp-panel-title"
          data-testid="mcp-panel"
          data-loading="true"
        >
          <div className="mcp-head">
            <h2 className="guard__title" id="mcp-panel-title">
              MCP 연동 (선택 모듈)
            </h2>
            <button
              type="button"
              className="icon-btn"
              aria-label="MCP 연동 닫기"
              title="닫기"
              data-testid="mcp-close"
              onClick={onClose}
            >
              <Icon name="close" size={16} />
            </button>
          </div>
          <p className="guard__detail" data-testid="mcp-panel-loading">
            네이티브 호스트 확인 중…
          </p>
        </div>
      </div>
    );
  }

  return <McpPanelView controller={controller} currentFile={currentFile} onClose={onClose} />;
}

interface McpPanelViewProps extends McpPanelProps {
  readonly controller: McpIntegrationController;
}

function McpPanelView({ controller, currentFile, onClose }: McpPanelViewProps): React.JSX.Element {
  const dialogRef = useRef<HTMLDivElement>(null);
  useFocusTrap(dialogRef, true, onClose);

  const subscribe = useCallback((listener: () => void) => controller.subscribe(listener), [controller]);
  const getSnapshot = useCallback(() => controller.getState(), [controller]);
  const state = useSyncExternalStore(subscribe, getSnapshot, getSnapshot);

  const [manifest, setManifest] = useState<McpManifestSummary | null>(null);
  const [manifestError, setManifestError] = useState<string | null>(null);
  const [toolName, setToolName] = useState('');
  const [toolArgs, setToolArgs] = useState('');
  const [toolInputError, setToolInputError] = useState<string | null>(null);

  // 패널을 다시 열었을 때, 켜져 있고 호스트가 있으면 현재 호스트 상태를 새로 읽는다.
  useEffect(() => {
    const initial = controller.getState();
    if (initial.enabled && initial.host.present) void controller.refresh();
  }, [controller]);

  useEffect(() => {
    let cancelled = false;
    void loadOfficeMcpManifest()
      .then((summary) => {
        if (!cancelled) setManifest(summary);
      })
      .catch((cause: unknown) => {
        if (!cancelled) {
          setManifestError(cause instanceof Error ? cause.message : String(cause));
        }
      });
    return () => {
      cancelled = true;
    };
  }, []);

  const idle = state.busy === 'idle';
  const canHostAction = state.enabled && state.host.present && idle;
  const connecting = state.connection.state === 'connecting' || state.connection.state === 'reconnecting';
  const connected = state.connection.state === 'connected';
  const moduleActive = state.module.state === 'ACTIVE';
  const moduleRegistered = state.module.state !== 'NOT_REGISTERED';
  const canCancel =
    state.enabled &&
    state.host.present &&
    (state.busy === 'connecting' ||
      state.busy === 'reconnecting' ||
      state.busy === 'calling-tool' ||
      state.pendingApprovals.length > 0);
  const pendingApproval = state.pendingApprovals[0] ?? null;
  const permissionCounts = manifest?.permissionCounts ?? { allow: 0, ask: 0, deny: 0 };
  const toolBusy = state.busy === 'calling-tool';
  const canOpenTool = canHostAction && connected && toolName.trim() !== '';

  const registerFile = (): void => {
    if (currentFile === null) return;
    void controller.addDocument(currentFile);
  };

  const runTool = (): void => {
    let parsed: unknown = {};
    const text = toolArgs.trim();
    if (text !== '') {
      try {
        parsed = JSON.parse(text);
      } catch (cause) {
        setToolInputError(`도구 인자가 JSON 이 아닙니다: ${cause instanceof Error ? cause.message : String(cause)}`);
        return;
      }
    }
    setToolInputError(null);
    void controller.callTool(toolName.trim(), parsed);
  };

  return (
    <div className="guard" data-testid="mcp-panel-root">
      <div
        className="guard__dialog mcp-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="mcp-panel-title"
        data-testid="mcp-panel"
        ref={dialogRef}
      >
        <div className="mcp-head">
          <h2 className="guard__title" id="mcp-panel-title">
            MCP 연동 (선택 모듈)
          </h2>
          <button
            type="button"
            className="icon-btn"
            aria-label="MCP 연동 닫기"
            title="닫기"
            data-testid="mcp-close"
            onClick={onClose}
          >
            <Icon name="close" size={16} />
          </button>
        </div>
        <p className="guard__detail">
          Office Common Engine은 그대로이고, 이 패널은 선택 모듈인 Office MCP Module의 상태와 권한
          정책만 보여 줍니다. 꺼짐 상태의 Workbench는 MCP·네트워크 없이 R1.3과 동일하게 동작합니다.
        </p>

        <section className="mcp-section" aria-label="MCP 연동 켜기와 끄기">
          <div className="mcp-row">
            <span className="mcp-row__label">MCP 연동</span>
            <button
              type="button"
              role="switch"
              aria-checked={state.enabled}
              className={`btn${state.enabled ? ' btn--accent' : ''}`}
              data-testid="mcp-toggle"
              onClick={() => void controller.setEnabled(!state.enabled)}
            >
              {state.enabled ? '켜짐' : '꺼짐'}
            </button>
          </div>
          <p className="mcp-note" data-testid="mcp-enable-note">
            {state.enabled
              ? 'MCP 연동이 켜져 있습니다 — 선택 모듈과만 연결하며, 독립 실행 기능에는 관여하지 않습니다.'
              : '꺼짐 — 독립 실행(오프라인)은 MCP 없이 그대로 동작합니다.'}
          </p>
          <div className="mcp-row">
            <span className="mcp-row__label">네이티브 호스트</span>
            <span
              data-testid="mcp-host-status"
              data-present={state.host.present ? 'true' : 'false'}
              data-code={state.hostError?.code ?? ''}
            >
              {state.host.present
                ? `${state.host.name ?? 'native'} ${state.host.version ?? ''}`.trim()
                : '없음 — 브라우저 단독 실행'}
            </span>
          </div>
          {state.hostError === null ? null : (
            <p className="guard__error" role="alert" data-testid="mcp-host-error" data-code={state.hostError.code}>
              {describeMcpError(state.hostError)}
            </p>
          )}
          {state.host.present ? (
            <div className="mcp-row">
              <span className="mcp-row__label">MCP 서버 프로세스</span>
              <span
                data-testid="mcp-server-state"
                data-state={state.server.state}
                data-transport={state.server.transport}
                data-pid={state.server.pid ?? ''}
              >
                {state.server.state}
                {state.server.pid === null ? '' : ` · pid ${state.server.pid}`} · {state.server.transport}
              </span>
            </div>
          ) : (
            <p className="mcp-note mcp-note--warn" data-testid="mcp-native-only-note">
              브라우저 단독 빌드는 셸 명령이나 로컬 서버를 실행하지 않습니다. 모듈 등록·연결·파일
              등록은 네이티브 호스트(데스크톱 셸)에서만 가능합니다.
            </p>
          )}
        </section>

        <section className="mcp-section" data-testid="mcp-module-section" aria-label="모듈 등록과 상태">
          <h3 className="mcp-section__title">모듈</h3>
          <dl className="mcp-kv">
            <div>
              <dt>모듈 ID</dt>
              <dd data-testid="mcp-module-id">{state.module.moduleId}</dd>
            </div>
            <div>
              <dt>버전</dt>
              <dd data-testid="mcp-module-version">{state.module.version}</dd>
            </div>
            <div>
              <dt>상태</dt>
              <dd data-testid="mcp-module-state" data-state={state.module.state}>
                {state.module.state} · {MODULE_STATE_LABEL[state.module.state]}
              </dd>
            </div>
            <div>
              <dt>도구</dt>
              <dd data-testid="mcp-module-toolcount">{state.module.toolCount}개</dd>
            </div>
          </dl>
          <div className="mcp-actions">
            <button
              type="button"
              className="btn"
              data-testid="mcp-register"
              disabled={!canHostAction || moduleRegistered}
              onClick={() => void controller.registerModule()}
            >
              모듈 등록
            </button>
            <button
              type="button"
              className="btn"
              data-testid="mcp-unregister"
              disabled={!canHostAction || !moduleRegistered}
              onClick={() => void controller.unregisterModule()}
            >
              등록 해제
            </button>
            <button
              type="button"
              className="btn"
              data-testid="mcp-start"
              disabled={!canHostAction || !(state.module.state === 'DETACHED' || state.module.state === 'FAILED')}
              onClick={() => void controller.startModule()}
            >
              기동
            </button>
            <button
              type="button"
              className="btn"
              data-testid="mcp-stop"
              disabled={!canHostAction || !moduleActive}
              onClick={() => void controller.stopModule()}
            >
              정지
            </button>
            <button
              type="button"
              className="btn"
              data-testid="mcp-refresh"
              disabled={!canHostAction}
              onClick={() => void controller.refresh()}
            >
              상태 새로고침
            </button>
          </div>
        </section>

        <section className="mcp-section" data-testid="mcp-connection-section" aria-label="MCP 연결 상태">
          <h3 className="mcp-section__title">연결</h3>
          <p className="mcp-row" data-testid="mcp-connection-row">
            <span className="mcp-row__label">상태</span>
            <span data-testid="mcp-connection-state" data-state={state.connection.state}>
              {CONNECTION_PHASE_LABEL[state.connection.state]} ({state.connection.state})
            </span>
            <span className="mcp-note" data-testid="mcp-connection-generation">
              세대 {state.connection.generation ?? '—'}
            </span>
          </p>
          {state.connection.lastError === null ? null : (
            <p className="guard__error" role="alert" data-testid="mcp-connection-error">
              {state.connection.lastError.code}: {state.connection.lastError.message}
              {state.connection.lastError.documentUnchanged === true ? ' · 문서 무변경' : ''}
            </p>
          )}
          <div className="mcp-actions">
            <button
              type="button"
              className="btn"
              data-testid="mcp-connect"
              disabled={!canHostAction || connecting || connected}
              onClick={() => void controller.connect()}
            >
              연결
            </button>
            <button
              type="button"
              className="btn"
              data-testid="mcp-disconnect"
              disabled={!canHostAction || !(connected || connecting)}
              onClick={() => void controller.disconnect()}
            >
              연결 해제
            </button>
            <button
              type="button"
              className="btn"
              data-testid="mcp-reconnect"
              disabled={!canHostAction || !moduleRegistered}
              onClick={() => void controller.reconnect()}
            >
              재연결
            </button>
            <button
              type="button"
              className="btn btn--danger"
              data-testid="mcp-cancel"
              disabled={!canCancel}
              onClick={() => void controller.cancel()}
            >
              취소
            </button>
          </div>
        </section>

        <section className="mcp-section" data-testid="mcp-file-section" aria-label="허용 파일과 MCP 문서 작업">
          <h3 className="mcp-section__title">허용 파일</h3>
          <p className="mcp-note" data-testid="mcp-current-file">
            {currentFile === null
              ? '열린 문서 없음'
              : `${currentFile.fileName} · ${formatBytes(currentFile.byteLength)} · ${
                  currentFile.documentId === null ? '문서 ID 없음(미저장 세션)' : currentFile.documentId
                }${
                  currentFile.originalDigest === null
                    ? ''
                    : ` · 원본 지문 ${currentFile.originalDigest.slice(0, 23)}…`
                }`}
          </p>
          <div className="mcp-actions">
            <button
              type="button"
              className="btn"
              data-testid="mcp-register-file"
              disabled={!canHostAction || currentFile === null}
              onClick={registerFile}
            >
              현재 문서 허용
            </button>
          </div>
          {state.files.length === 0 ? (
            <p className="mcp-note" data-testid="mcp-file-list-empty">
              허용된 파일 없음 — MCP는 허용 파일로 등록된 문서만 열 수 있습니다
            </p>
          ) : (
            <ul className="mcp-files mcp-files--cards" data-testid="mcp-file-list">
              {state.files.map((file) => {
                const mcpDocument = file.mcpDocument ?? null;
                const documentActionDisabled = !canHostAction || !connected;
                return (
                  <li key={file.fileId} data-testid={`mcp-file-${file.fileId}`} data-file-id={file.fileId}>
                    <div className="mcp-file__head">
                      <code>{file.fileId}</code> · {file.fileName} · {formatBytes(file.byteLength)}
                    </div>
                    {file.workspaceId == null || file.path == null ? null : (
                      <div className="mcp-note" data-testid={`mcp-file-workspace-${file.fileId}`}>
                        workspace {file.workspaceId} · {file.path}
                      </div>
                    )}
                    <div
                      className="mcp-note"
                      data-testid={`mcp-doc-state-${file.fileId}`}
                      data-document-id={mcpDocument?.documentId ?? ''}
                      data-revision={mcpDocument?.revision ?? ''}
                      data-dirty={mcpDocument?.dirty === true ? 'true' : 'false'}
                    >
                      {mcpDocument === null
                        ? 'MCP 세션에 열린 문서 없음'
                        : `MCP 문서 ${mcpDocument.documentId} · revision ${mcpDocument.revision}${
                            mcpDocument.dirty ? ' · 편집됨' : ''
                          }`}
                    </div>
                    <div className="mcp-actions">
                      <button
                        type="button"
                        className="btn"
                        data-testid={`mcp-doc-open-${file.fileId}`}
                        disabled={documentActionDisabled || mcpDocument !== null}
                        onClick={() => void controller.openDocument(file.fileId)}
                      >
                        열기
                      </button>
                      <button
                        type="button"
                        className="btn"
                        data-testid={`mcp-doc-validate-${file.fileId}`}
                        disabled={documentActionDisabled || mcpDocument === null}
                        onClick={() => void controller.validateDocument(file.fileId)}
                      >
                        검증
                      </button>
                      <button
                        type="button"
                        className="btn"
                        data-testid={`mcp-doc-save-${file.fileId}`}
                        disabled={documentActionDisabled || mcpDocument === null}
                        onClick={() => void controller.saveDocument(file.fileId)}
                      >
                        저장
                      </button>
                      <button
                        type="button"
                        className="btn"
                        data-testid={`mcp-doc-close-${file.fileId}`}
                        disabled={documentActionDisabled || mcpDocument === null}
                        onClick={() => void controller.closeDocument(file.fileId)}
                      >
                        닫기
                      </button>
                      <button
                        type="button"
                        className="btn"
                        data-testid={`mcp-doc-reopen-${file.fileId}`}
                        disabled={documentActionDisabled || mcpDocument === null}
                        onClick={() => void controller.reopenDocument(file.fileId)}
                      >
                        재개방
                      </button>
                      <button
                        type="button"
                        className="btn"
                        data-testid={`mcp-remove-file-${file.fileId}`}
                        disabled={!canHostAction}
                        onClick={() => void controller.removeDocument(file.fileId)}
                      >
                        허용 해제
                      </button>
                    </div>
                  </li>
                );
              })}
            </ul>
          )}
        </section>

        <section className="mcp-section" data-testid="mcp-call-section" aria-label="MCP 도구 호출">
          <h3 className="mcp-section__title">도구 호출 (MCP 세션 경유)</h3>
          <p className="mcp-note">
            연결된 MCP 세션으로 실제 도구를 호출합니다. ask 권한 도구(mutation·create·save)는 승인 요청이
            올라오면 아래 승인 상자에서 허용/거절을 고릅니다.
          </p>
          <input
            type="text"
            className="mcp-input"
            data-testid="mcp-tool-name"
            list="mcp-tool-name-options"
            placeholder="도구 이름 (예: xlsx_cell_set)"
            value={toolName}
            onChange={(event) => setToolName(event.target.value)}
          />
          <datalist id="mcp-tool-name-options">
            {(manifest?.tools ?? []).map((tool) => (
              <option key={tool.name} value={tool.name} />
            ))}
          </datalist>
          <textarea
            className="mcp-textarea"
            data-testid="mcp-tool-args"
            rows={3}
            spellCheck={false}
            placeholder='도구 인자 JSON (예: {"documentId":"mcp:file:1:1","input":{"sheet":"Data"}})'
            value={toolArgs}
            onChange={(event) => setToolArgs(event.target.value)}
          />
          {toolInputError === null ? null : (
            <p className="mcp-feedback mcp-feedback--warn" role="alert" data-testid="mcp-tool-args-error">
              {toolInputError}
            </p>
          )}
          <div className="mcp-actions">
            <button
              type="button"
              className="btn btn--accent"
              data-testid="mcp-tool-run"
              disabled={!canOpenTool || toolBusy}
              onClick={runTool}
            >
              도구 실행
            </button>
            {toolBusy ? (
              <span className="mcp-note" data-testid="mcp-tool-busy">
                도구 호출 진행 중… 취소하려면 위의 취소 버튼
              </span>
            ) : null}
          </div>
          {state.lastToolResult === null ? null : (
            <div
              className={`mcp-tool-result mcp-tool-result--${state.lastToolResult.ok ? 'ok' : 'error'}`}
              data-testid="mcp-tool-result"
              data-ok={state.lastToolResult.ok ? 'true' : 'false'}
              data-code={state.lastToolResult.error?.code ?? ''}
              data-tool={state.lastToolResult.tool}
              role={state.lastToolResult.ok ? 'status' : 'alert'}
            >
              <div className="mcp-tool-result__head">
                <strong>{state.lastToolResult.tool}</strong>{' '}
                {state.lastToolResult.ok ? (
                  <span>성공</span>
                ) : (
                  <span>실패 — {describeMcpError(state.lastToolResult.error ?? { code: 'HOST_ERROR', message: '알 수 없는 오류' })}</span>
                )}
              </div>
              {state.lastToolResult.ok ? (
                <pre className="mcp-tool-result__body">{summarizeResult(state.lastToolResult)}</pre>
              ) : (
                <pre className="mcp-tool-result__body">
                  {`code: ${state.lastToolResult.error?.code ?? 'HOST_ERROR'}\nmessage: ${
                    state.lastToolResult.error?.message ?? ''
                  }${state.lastToolResult.error?.documentUnchanged === true ? '\ndocumentUnchanged: true' : ''}${
                    state.lastToolResult.error?.recoverable === false ? '\nrecoverable: false' : ''
                  }${
                    describeMcpErrorDetails(state.lastToolResult.error ?? { code: 'HOST_ERROR', message: '' }) === null
                      ? ''
                      : `\ndetails: ${describeMcpErrorDetails(state.lastToolResult.error ?? { code: 'HOST_ERROR', message: '' })}`
                  }`}
                </pre>
              )}
            </div>
          )}
        </section>

        {state.feedback === null ? null : (
          <p
            className={`mcp-feedback mcp-feedback--${state.feedback.kind}`}
            role={state.feedback.kind === 'error' ? 'alert' : 'status'}
            data-testid="mcp-feedback"
            data-kind={state.feedback.kind}
            data-code={state.feedback.code ?? ''}
          >
            {state.feedback.text}
          </p>
        )}

        {pendingApproval === null ? null : (
          <div
            className="mcp-approval"
            data-testid="mcp-approval-dialog"
            role="alertdialog"
            aria-modal="true"
            aria-label="호스트 승인 요청"
          >
            <h3 className="mcp-section__title">
              호스트 승인 요청 — <code data-testid="mcp-approval-tool">{pendingApproval.tool}</code>
            </h3>
            <dl className="mcp-kv">
              <div>
                <dt>효과 / 권한</dt>
                <dd data-testid="mcp-approval-effect">
                  {pendingApproval.effect} / {pendingApproval.permission}
                </dd>
              </div>
              <div>
                <dt>functionId</dt>
                <dd>{pendingApproval.functionId ?? '—'}</dd>
              </div>
              <div>
                <dt>documentId</dt>
                <dd data-testid="mcp-approval-document">{pendingApproval.documentId ?? '—'}</dd>
              </div>
              <div>
                <dt>대상</dt>
                <dd data-testid="mcp-approval-path">
                  {pendingApproval.workspaceId === null
                    ? '—'
                    : `${pendingApproval.workspaceId}/${pendingApproval.path ?? ''}`}
                </dd>
              </div>
            </dl>
            <pre className="mcp-approval__input" data-testid="mcp-approval-input">
              {prettyJson(pendingApproval.input)}
            </pre>
            <div className="mcp-actions">
              <button
                type="button"
                className="btn btn--accent"
                data-testid="mcp-approval-allow"
                onClick={() => void controller.decideApproval('allow')}
              >
                허용
              </button>
              <button
                type="button"
                className="btn btn--danger"
                data-testid="mcp-approval-deny"
                onClick={() => void controller.decideApproval('deny')}
              >
                거절
              </button>
            </div>
          </div>
        )}

        <section className="mcp-section" data-testid="mcp-manifest-section" aria-label="도구 manifest와 권한 정책">
          <h3 className="mcp-section__title">
            도구 manifest · 권한 정책{' '}
            <span className="chip chip--wide" data-testid="mcp-manifest-candidate">
              A 계약 정렬 · office@{MCP_OFFICE_MODULE_VERSION}
            </span>
          </h3>
          {manifest === null ? (
            <p className="mcp-note" data-testid="mcp-manifest-loading">
              {manifestError === null ? '도구 목록 불러오는 중…' : `도구 목록을 불러오지 못했습니다: ${manifestError}`}
            </p>
          ) : (
            <>
              <p className="mcp-counts" data-testid="mcp-manifest-summary">
                <span>
                  전체 <strong data-testid="mcp-tool-count">{manifest.toolCount}</strong>개 (엔진{' '}
                  <span data-testid="mcp-engine-count">{manifest.engineCount}</span> · 생명주기{' '}
                  <span data-testid="mcp-lifecycle-count">{manifest.lifecycleCount}</span>)
                </span>
                <span data-testid="mcp-format-counts">
                  xlsx {manifest.formatCounts.xlsx} · pptx {manifest.formatCounts.pptx} · docx{' '}
                  {manifest.formatCounts.docx} · 생명주기 {manifest.formatCounts.all}
                </span>
                <span data-testid="mcp-perm-allow" data-perm="allow">
                  {PERMISSION_LABEL.allow} {permissionCounts.allow}
                </span>
                <span data-testid="mcp-perm-ask" data-perm="ask">
                  {PERMISSION_LABEL.ask} {permissionCounts.ask}
                </span>
                <span data-testid="mcp-perm-deny" data-perm="deny">
                  {PERMISSION_LABEL.deny} {permissionCounts.deny}
                </span>
              </p>
              <p className="mcp-note" data-testid="mcp-policy-note">
                정본 정책(@pkpilot0026/office-mcp-module): read/validate/session allow · mutation/create
                ask(host 승인 훅) · delete deny · external-send/미등록 deny. 도구 이름은 functionId의 '.' →
                '_' 기계적 투영(예: pptx_text_set). 출처: office-mcp-module registry · 모듈{' '}
                {manifest.moduleId}@{manifest.moduleVersion} · 도구 manifest {manifest.toolManifestVersion} ·
                계약 {manifest.contractVersion} · digest {manifest.digest.slice(0, 16)}…
              </p>
              <ul className="mcp-tools" data-testid="mcp-tool-list">
                {manifest.tools.map((tool) => (
                  <li
                    key={tool.name}
                    data-testid={`mcp-tool-${tool.name}`}
                    data-permission={tool.permission}
                    data-effect={tool.effect}
                    data-kind={tool.kind}
                    data-destructive={tool.destructive ? 'true' : 'false'}
                    data-function-id={tool.functionId ?? ''}
                    title={`${tool.permissionReason} · functionId ${tool.functionId ?? '—'}`}
                  >
                    <code>{tool.name}</code>
                    <span className="mcp-badge" data-perm={tool.permission}>
                      {tool.permission}
                    </span>
                    <span className="mcp-tool__title">{tool.titleKo}</span>
                  </li>
                ))}
              </ul>
            </>
          )}
        </section>
      </div>
    </div>
  );
}
