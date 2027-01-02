/**
 * 서버 배포용 진입점 — 같은 App에 에이전트 버튼을 더한다. GitHub Pages는 `main.tsx`를 쓴다.
 *
 * 에이전트는 따로 불러오므로, 그 코드나 백엔드가 없어도 문서 화면은 그대로 동작한다.
 */
import { Component, StrictMode, Suspense, lazy, type ReactNode } from 'react';
import { createRoot } from 'react-dom/client';

import { App } from './App';
import type { DocumentHostRef } from './lib/document-host';
import './styles/tokens.css';
import './styles/app.css';

const AgentDock = lazy(() => import('./agent/AgentDock'));
const rawAgentPath = (import.meta.env['VITE_AGENT_PATH'] as string | undefined) ?? '/admin/micro-agent/';
const agentUrl = new URL(rawAgentPath.endsWith('/') ? rawAgentPath : `${rawAgentPath}/`, window.location.origin);
const host: DocumentHostRef = { current: null };

class Optional extends Component<{ children: ReactNode }, { failed: boolean }> {
  override state = { failed: false };
  static getDerivedStateFromError(): { failed: boolean } {
    return { failed: true };
  }
  override render(): ReactNode {
    return this.state.failed ? null : this.props.children;
  }
}

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <App hostRef={host} />
    <Optional>
      <Suspense fallback={null}>
        <AgentDock host={host} agentUrl={agentUrl} />
      </Suspense>
    </Optional>
  </StrictMode>,
);
