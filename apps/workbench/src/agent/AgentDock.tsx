/** 오른쪽 아래 버튼과 미니 창. `hd2-mcp` 게이트웨이 기반 멀티 아티팩트 상태 스트립과 MicroAgent 대화 화면을 띄운다. */
import { useMemo, useRef, useState } from 'react';

import type { DocumentHostRef } from '../lib/document-host';
import './agent.css';
import type { ArtifactRole } from './artifact-client';
import { useArtifactSession } from './artifact-session';

const ROLE_LABEL: Readonly<Record<ArtifactRole, string>> = {
  source: '입력',
  target: '대상',
  output: '산출물',
};

function AgentWindow({
  host,
  agentUrl,
  hidden,
  onFold,
}: {
  host: DocumentHostRef;
  agentUrl: URL;
  hidden: boolean;
  onFold: () => void;
}): React.JSX.Element {
  const session = useArtifactSession(host, { poll: !hidden });
  const iframeSrc = useMemo(
    () => `${agentUrl.href}?profile=office-ops&session=${encodeURIComponent(session.sessionId)}`,
    [agentUrl.href, session.sessionId],
  );
  const inputRef = useRef<HTMLInputElement>(null);

  const counts = useMemo(() => {
    let source = 0;
    let target = 0;
    let output = 0;
    for (const item of session.artifacts) {
      if (item.role === 'source') source += 1;
      else if (item.role === 'target') target += 1;
      else output += 1;
    }
    return { source, target, output };
  }, [session.artifacts]);

  const handleAttachFiles = (list: FileList | null): void => {
    void session.uploadFiles(list);
    if (inputRef.current !== null) inputRef.current.value = '';
  };

  return (
    <section
      className="agent-window"
      hidden={hidden}
      aria-label="에이전트"
      data-testid="agent-window"
      data-state={session.offline ? 'offline' : 'ready'}
    >
      <header className="agent-window__bar">
        <div className="agent-window__actions">
          <button
            type="button"
            className="agent-window__button"
            disabled={session.busy}
            onClick={() => inputRef.current?.click()}
            data-testid="agent-attach"
          >
            + 파일
          </button>
          <input
            ref={inputRef}
            type="file"
            hidden
            multiple
            accept=".xlsx,.docx,.pptx"
            data-testid="agent-reference-input"
            onChange={(event) => handleAttachFiles(event.target.files)}
          />
          <button
            type="button"
            className="agent-window__button"
            disabled={session.busy}
            onClick={() => void session.syncActive()}
            data-testid="agent-sync-active"
          >
            현재 문서
          </button>
          <button
            type="button"
            className="agent-window__button"
            disabled={session.busy}
            onClick={() => void session.refresh(false)}
            data-testid="agent-refresh"
            aria-label="아티팩트 새로고침"
            title="새로고침"
          >
            ↻
          </button>
        </div>
        <button
          type="button"
          className="agent-window__button agent-window__fold"
          onClick={onFold}
          aria-label="에이전트 접기"
          title="접기 — 대화는 페이지를 닫을 때까지 이어집니다"
        >
          ─
        </button>
      </header>

      <div className="agent-window__strip" data-testid="agent-artifact-tray">
        {session.offline ? (
          <p className="agent-window__notice" role="status">
            아티팩트 서버에 연결할 수 없습니다. 문서 편집은 계속할 수 있습니다.
          </p>
        ) : null}
        {session.error !== '' ? (
          <p className="agent-window__error" role="alert">
            {session.error}
          </p>
        ) : null}

        <div className="agent-strip__summary">
          <span className="agent-strip__count">
            아티팩트 {session.artifacts.length}개
            {session.artifacts.length > 0 ? (
              <span className="agent-strip__breakdown">
                {' '}
                (입력 {counts.source} · 대상 {counts.target} · 산출물 {counts.output})
              </span>
            ) : null}
          </span>
          <button
            type="button"
            className="agent-strip__add"
            disabled={session.busy}
            onClick={() => inputRef.current?.click()}
          >
            + 파일
          </button>
        </div>

        {session.artifacts.length > 0 ? (
          <div className="agent-strip__chips" role="list" aria-label="세션 아티팩트 바로 열기">
            {session.artifacts.map((artifact) => {
              const isActive = session.activeFileName !== null && session.activeFileName === artifact.name;
              return (
                <button
                  key={artifact.artifactId}
                  type="button"
                  role="listitem"
                  className={`agent-chip${isActive ? ' agent-chip--active' : ''}`}
                  data-role={artifact.role}
                  disabled={session.busy}
                  onClick={() => void session.openInCanvas(artifact)}
                  title={`${artifact.name} (${ROLE_LABEL[artifact.role]}) — 클릭하여 캔버스에서 열기`}
                >
                  <span className={`agent-chip__kind agent-chip__kind--${artifact.kind}`}>
                    {artifact.kind.toUpperCase()}
                  </span>
                  <span className="agent-chip__name">{artifact.name}</span>
                  <span className={`agent-chip__role agent-chip__role--${artifact.role}`}>
                    {ROLE_LABEL[artifact.role]}
                  </span>
                </button>
              );
            })}
          </div>
        ) : null}
      </div>

      <iframe className="agent-window__chat" title="에이전트 대화" src={iframeSrc} />
    </section>
  );
}

export default function AgentDock({ host, agentUrl }: { host: DocumentHostRef; agentUrl: URL }): React.JSX.Element {
  const [open, setOpen] = useState(false);
  // 처음 열 때 창을 마운트하고, 접어도 창을 남겨 대화와 세션을 유지한다.
  const [started, setStarted] = useState(false);
  const show = (): void => {
    setStarted(true);
    setOpen(true);
  };
  return (
    <>
      {started ? <AgentWindow host={host} agentUrl={agentUrl} hidden={!open} onFold={() => setOpen(false)} /> : null}
      <button
        type="button"
        className="agent-button"
        hidden={open}
        onClick={show}
        data-testid="agent-open"
        aria-label="에이전트 열기"
        title="에이전트"
      >
        <svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinejoin="round" aria-hidden="true">
          <path d="M21 12a8 8 0 0 1-8 8H4l2-3.2A8 8 0 1 1 21 12Z" />
        </svg>
      </button>
    </>
  );
}
