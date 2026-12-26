/** 오른쪽 아래 버튼과 미니 창. 대화 화면은 MicroAgent의 화면을 그대로 띄운다. */
import { useEffect, useMemo, useRef, useState } from 'react';

import type { DocumentHostRef, HostDocument } from '../lib/document-host';
import './agent.css';
import { openLink, type LinkState } from './link';
import { openReference } from './references';

const MAX_REFERENCES = 5;

function AgentWindow({ host, agentUrl, hidden, onFold }: { host: DocumentHostRef; agentUrl: URL; hidden: boolean; onFold: () => void }): React.JSX.Element {
  const references = useMemo(() => new Map<string, HostDocument>(), []);
  const [files, setFiles] = useState<readonly { id: string; name: string }[]>([]);
  const [state, setState] = useState<LinkState>({ kind: 'connecting' });
  const [pageId, setPageId] = useState<string | null>(null);
  const [error, setError] = useState('');
  const input = useRef<HTMLInputElement>(null);
  const nextId = useRef(1);

  useEffect(
    () => openLink(agentUrl, host, { documents: references }, (next) => {
      setState(next);
      if (next.kind === 'connected') setPageId(next.pageId);
    }),
    [agentUrl, host, references],
  );

  const attach = async (list: FileList | null): Promise<void> => {
    setError('');
    for (const file of Array.from(list ?? [])) {
      if (references.size >= MAX_REFERENCES) {
        setError(`참고 파일은 ${MAX_REFERENCES}개까지 붙일 수 있습니다.`);
        break;
      }
      try {
        const id = `ref${nextId.current++}`;
        references.set(id, await openReference(file.name, new Uint8Array(await file.arrayBuffer())));
        setFiles((current) => [...current, { id, name: file.name }]);
      } catch (cause) {
        setError(`${file.name}: ${cause instanceof Error ? cause.message : String(cause)}`);
      }
    }
    if (input.current !== null) input.current.value = '';
  };

  return (
    <section className="agent-window" hidden={hidden} aria-label="에이전트" data-testid="agent-window" data-state={state.kind}>
      <header className="agent-window__bar">
        <button type="button" className="agent-window__button" onClick={() => input.current?.click()} data-testid="agent-attach">
          참고 파일 추가
        </button>
        <input
          ref={input} type="file" hidden multiple accept=".xlsx,.docx,.pptx" data-testid="agent-reference-input"
          onChange={(event) => void attach(event.target.files)}
        />
        <span className="agent-window__state" role="status">
          {state.kind === 'connected' ? '' : state.kind === 'connecting' ? '연결 중…' : state.reason}
        </span>
        <button type="button" className="agent-window__button" onClick={onFold} aria-label="에이전트 접기" title="접기 — 대화는 페이지를 닫을 때까지 이어집니다">
          ─
        </button>
      </header>
      {files.length === 0 && error === '' ? null : (
        <div className="agent-window__files">
          {files.map((file) => (
            <span key={file.id} className="agent-window__file" title={`${file.name} — 읽기만 합니다`}>
              <span>{file.name}</span>
              <button
                type="button" aria-label={`${file.name} 빼기`}
                onClick={() => {
                  references.delete(file.id);
                  setFiles((current) => current.filter((entry) => entry.id !== file.id));
                }}
              >
                ✕
              </button>
            </span>
          ))}
          {error === '' ? null : <span className="agent-window__error" role="alert">{error}</span>}
        </div>
      )}
      {pageId === null ? (
        <p className="agent-window__empty">
          {state.kind === 'offline' ? '에이전트를 쓸 수 없습니다. 문서 작업은 계속할 수 있습니다.' : '에이전트에 연결하고 있습니다.'}
        </p>
      ) : (
        <iframe className="agent-window__chat" title="에이전트 대화" src={`${agentUrl.href}#page=${encodeURIComponent(pageId)}`} />
      )}
    </section>
  );
}

export default function AgentDock({ host, agentUrl }: { host: DocumentHostRef; agentUrl: URL }): React.JSX.Element {
  const [open, setOpen] = useState(false);
  // 처음 열 때 연결하고, 그 뒤에는 접어도 창을 남겨 대화와 연결을 유지한다. 새로고침하면 새 대화다.
  const [started, setStarted] = useState(false);
  const show = (): void => {
    setStarted(true);
    setOpen(true);
  };
  return (
    <>
      {started ? <AgentWindow host={host} agentUrl={agentUrl} hidden={!open} onFold={() => setOpen(false)} /> : null}
      <button type="button" className="agent-button" hidden={open} onClick={show} data-testid="agent-open" aria-label="에이전트 열기" title="에이전트">
      <svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinejoin="round" aria-hidden="true">
        <path d="M21 12a8 8 0 0 1-8 8H4l2-3.2A8 8 0 1 1 21 12Z" />
      </svg>
    </button>
    </>
  );
}
