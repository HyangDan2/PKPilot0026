/** 오른쪽 아래 버튼과 미니 창. `hd2-mcp` 게이트웨이 기반 멀티 아티팩트 트레이와 MicroAgent 대화 화면을 띄운다. */
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';

import type { DocumentHostRef } from '../lib/document-host';
import './agent.css';
import {
  ArtifactApiError,
  deleteArtifact,
  downloadArtifact,
  listSessionArtifacts,
  updateArtifactRole,
  uploadArtifact,
  type ArtifactRole,
  type OfficeArtifact,
} from './artifact-client';

const POLL_INTERVAL_MS = 4000;

const ROLE_LABEL: Record<ArtifactRole, string> = {
  source: '입력',
  target: '대상',
  output: '산출물',
};

function triggerBrowserDownload(bytes: Uint8Array, fileName: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const url = URL.createObjectURL(new Blob([copy]));
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  anchor.style.display = 'none';
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function isUnavailableError(cause: unknown): boolean {
  if (cause instanceof TypeError) return true;
  if (cause instanceof ArtifactApiError) {
    return cause.status === 404 || cause.status === 502 || cause.status === 503 || cause.status === 504;
  }
  return false;
}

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
  const sessionId = useMemo(() => crypto.randomUUID(), []);
  const iframeSrc = useMemo(
    () => `${agentUrl.href}?profile=office-ops&session=${encodeURIComponent(sessionId)}`,
    [agentUrl.href, sessionId],
  );

  const [artifacts, setArtifacts] = useState<readonly OfficeArtifact[]>([]);
  const [busy, setBusy] = useState(false);
  const [offline, setOffline] = useState(false);
  const [error, setError] = useState('');
  const inputRef = useRef<HTMLInputElement>(null);
  const autoSyncedRef = useRef(false);
  const initialLoadedRef = useRef(false);

  const refreshArtifacts = useCallback(
    async (allowAutoSync = false): Promise<void> => {
      try {
        const res = await listSessionArtifacts(sessionId);
        setOffline(false);
        setError('');
        if (allowAutoSync && res.artifacts.length === 0 && !autoSyncedRef.current) {
          autoSyncedRef.current = true;
          const active = await host.current?.exportActiveBytes?.();
          if (active !== null && active !== undefined) {
            const uploaded = await uploadArtifact(sessionId, active.fileName, 'source', active.bytes);
            setArtifacts([uploaded]);
            return;
          }
        }
        setArtifacts(res.artifacts);
      } catch (cause) {
        if (isUnavailableError(cause)) {
          setOffline(true);
          setError('');
        } else {
          setError(cause instanceof Error ? cause.message : String(cause));
        }
      }
    },
    [host, sessionId],
  );

  useEffect(() => {
    if (hidden) return;
    const isInitial = !initialLoadedRef.current;
    initialLoadedRef.current = true;
    void refreshArtifacts(isInitial);
    const timer = window.setInterval(() => {
      void refreshArtifacts(false);
    }, POLL_INTERVAL_MS);
    return () => {
      window.clearInterval(timer);
    };
  }, [hidden, refreshArtifacts]);

  const handleAttachFiles = async (list: FileList | null): Promise<void> => {
    const picked = Array.from(list ?? []);
    if (picked.length === 0) return;
    setBusy(true);
    setError('');
    try {
      for (const file of picked) {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const uploaded = await uploadArtifact(sessionId, file.name, 'source', bytes);
        setArtifacts((prev) => {
          const filtered = prev.filter((item) => item.artifactId !== uploaded.artifactId);
          return [...filtered, uploaded];
        });
      }
      setOffline(false);
    } catch (cause) {
      if (isUnavailableError(cause)) {
        setOffline(true);
      }
      setError(cause instanceof Error ? cause.message : String(cause));
    } finally {
      setBusy(false);
      if (inputRef.current !== null) inputRef.current.value = '';
    }
  };

  const handleSyncActive = async (): Promise<void> => {
    setBusy(true);
    setError('');
    try {
      const active = await host.current?.exportActiveBytes?.();
      if (active === null || active === undefined) {
        setError('열린 문서가 없습니다.');
        return;
      }
      const uploaded = await uploadArtifact(sessionId, active.fileName, 'source', active.bytes);
      setArtifacts((prev) => {
        const filtered = prev.filter((item) => item.artifactId !== uploaded.artifactId);
        return [...filtered, uploaded];
      });
      setOffline(false);
    } catch (cause) {
      if (isUnavailableError(cause)) {
        setOffline(true);
      }
      setError(cause instanceof Error ? cause.message : String(cause));
    } finally {
      setBusy(false);
    }
  };

  const handleToggleRole = async (artifact: OfficeArtifact): Promise<void> => {
    if (artifact.role === 'output') return;
    const nextRole = artifact.role === 'source' ? 'target' : 'source';
    setError('');
    try {
      const updated = await updateArtifactRole(sessionId, artifact.artifactId, nextRole);
      setArtifacts((prev) => prev.map((item) => (item.artifactId === updated.artifactId ? updated : item)));
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : String(cause));
    }
  };

  const handleOpenInCanvas = async (artifact: OfficeArtifact): Promise<void> => {
    setBusy(true);
    setError('');
    try {
      const bytes = await downloadArtifact(sessionId, artifact.artifactId);
      await host.current?.openBytes?.(artifact.name, bytes);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : String(cause));
    } finally {
      setBusy(false);
    }
  };

  const handleDownload = async (artifact: OfficeArtifact): Promise<void> => {
    setError('');
    try {
      const bytes = await downloadArtifact(sessionId, artifact.artifactId);
      triggerBrowserDownload(bytes, artifact.name);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : String(cause));
    }
  };

  const handleRemove = async (artifact: OfficeArtifact): Promise<void> => {
    setError('');
    try {
      await deleteArtifact(sessionId, artifact.artifactId);
      setArtifacts((prev) => prev.filter((item) => item.artifactId !== artifact.artifactId));
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : String(cause));
    }
  };

  return (
    <section
      className="agent-window"
      hidden={hidden}
      aria-label="에이전트"
      data-testid="agent-window"
      data-state={offline ? 'offline' : 'ready'}
    >
      <header className="agent-window__bar">
        <div className="agent-window__actions">
          <button
            type="button"
            className="agent-window__button"
            disabled={busy}
            onClick={() => inputRef.current?.click()}
            data-testid="agent-attach"
          >
            파일 추가
          </button>
          <input
            ref={inputRef}
            type="file"
            hidden
            multiple
            accept=".xlsx,.docx,.pptx"
            data-testid="agent-reference-input"
            onChange={(event) => void handleAttachFiles(event.target.files)}
          />
          <button
            type="button"
            className="agent-window__button"
            disabled={busy}
            onClick={() => void handleSyncActive()}
            data-testid="agent-sync-active"
          >
            현재 문서 올리기
          </button>
          <button
            type="button"
            className="agent-window__button"
            disabled={busy}
            onClick={() => void refreshArtifacts(false)}
            data-testid="agent-refresh"
          >
            새로고침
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

      {artifacts.length > 0 || error !== '' || offline ? (
        <div className="agent-window__tray" data-testid="agent-artifact-tray">
          {offline ? (
            <p className="agent-window__notice" role="status">
              아티팩트 서버에 연결할 수 없습니다. 문서 편집은 계속할 수 있습니다.
            </p>
          ) : null}
          {error !== '' ? (
            <p className="agent-window__error" role="alert">
              {error}
            </p>
          ) : null}
          {artifacts.length > 0 ? (
            <ul className="agent-window__artifacts">
              {artifacts.map((artifact) => (
                <li key={artifact.artifactId} className="agent-artifact" data-role={artifact.role}>
                  <span className="agent-artifact__kind">{artifact.kind.toUpperCase()}</span>
                  <span className="agent-artifact__name" title={artifact.name}>
                    {artifact.name}
                  </span>
                  {artifact.role === 'output' ? (
                    <span className="agent-artifact__role agent-artifact__role--output">{ROLE_LABEL.output}</span>
                  ) : (
                    <button
                      type="button"
                      className="agent-artifact__role"
                      onClick={() => void handleToggleRole(artifact)}
                      title="클릭하여 입력/대상 역할 전환"
                    >
                      {ROLE_LABEL[artifact.role]}
                    </button>
                  )}
                  <div className="agent-artifact__ops">
                    <button
                      type="button"
                      className="agent-artifact__op"
                      disabled={busy}
                      onClick={() => void handleOpenInCanvas(artifact)}
                      title="HD2Office 캔버스에서 열기"
                    >
                      열기
                    </button>
                    <button
                      type="button"
                      className="agent-artifact__op"
                      onClick={() => void handleDownload(artifact)}
                      title="파일 다운로드"
                    >
                      저장
                    </button>
                    <button
                      type="button"
                      className="agent-artifact__op agent-artifact__op--remove"
                      onClick={() => void handleRemove(artifact)}
                      aria-label={`${artifact.name} 삭제`}
                      title="목록에서 제거"
                    >
                      ✕
                    </button>
                  </div>
                </li>
              ))}
            </ul>
          ) : null}
        </div>
      ) : null}

      <iframe className="agent-window__chat" title="에이전트 대화" src={iframeSrc} />
    </section>
  );
}

export default function AgentDock({ host, agentUrl }: { host: DocumentHostRef; agentUrl: URL }): React.JSX.Element {
  const [open, setOpen] = useState(false);
  // 처음 열 때 세션을 만들고, 그 뒤에는 접어도 창을 남겨 대화와 세션을 유지한다. 새로고침하면 새 세션이다.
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
