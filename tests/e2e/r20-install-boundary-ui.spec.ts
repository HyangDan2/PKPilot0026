import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

/**
 * R2.0 P1-1 잔여 교정 — 설치 경계 UI 표시 E2E.
 *
 * 데스크톱(Tauri)에서는 `tauri-host.ts` 가 `invoke('mcp_host_call')` 로 Rust 설치 경계를 부르고,
 * 브라우저 단독 빌드에서는 이 스펙처럼 `window.__PKPILOT_MCP_HOST_TRANSPORT__`(RPC transport)가
 * 같은 `createNativeHostBridge` 를 감싼다. 여기서는 Rust 가 돌려주는 것과 같은 **구조화된 설치 경계
 * 오류 봉투**를 transport 가 거절하면 패널이 정확한 코드·한국어 안내를 표시하고 거짓 연결(ACTIVE/connected)을
 * 만들지 않는지, 설치가 끝난 뒤 새로고침하면 오류가 지워지는지 검증한다.
 * (frozen SDK 불필요 — CI Playwright smoke 에서도 실행된다.)
 */

async function openMcpPanel(page: Page): Promise<void> {
  await page.getByTestId('more-menu').click();
  await expect(page.getByTestId('more-menu-list')).toBeVisible();
  await page.getByTestId('mcp-settings-open').click();
  await expect(page.getByTestId('mcp-panel')).toBeVisible();
}

const HEALTHY_STATUS = {
  host: { name: 'HD2Lab Office Desktop Host', version: '0.2.0-p1.1-candidate' },
  module: {
    moduleId: 'office',
    name: 'Office Standalone',
    version: '2.0.0',
    state: 'NOT_REGISTERED',
    toolCount: 0,
    registeredAt: null,
  },
  connection: { serverId: 'office-standalone', state: 'disconnected', generation: null, lastError: null },
  files: [],
  server: { state: 'stopped', pid: null, transport: 'stdio' },
};

interface BoundaryErrorPayload {
  readonly code: string;
  readonly message: string;
  readonly recoverable: boolean;
  readonly documentUnchanged: boolean;
  readonly details?: Record<string, unknown>;
}

async function installBoundaryTransport(page: Page, error: BoundaryErrorPayload): Promise<void> {
  await page.addInitScript((payload: BoundaryErrorPayload) => {
    const record = window as unknown as Record<string, unknown>;
    record['__PKPILOT_IB_INSTALLED__'] = false;
    record['__PKPILOT_MCP_HOST_TRANSPORT__'] = {
      async call(): Promise<unknown> {
        if (record['__PKPILOT_IB_INSTALLED__'] === true) {
          return {
            host: { name: 'HD2Lab Office Desktop Host', version: '0.2.0-p1.1-candidate' },
            module: {
              moduleId: 'office',
              name: 'Office Standalone',
              version: '2.0.0',
              state: 'NOT_REGISTERED',
              toolCount: 0,
              registeredAt: null,
            },
            connection: { serverId: 'office-standalone', state: 'disconnected', generation: null, lastError: null },
            files: [],
            server: { state: 'stopped', pid: null, transport: 'stdio' },
          };
        }
        throw payload;
      },
      subscribe(): () => void {
        return () => undefined;
      },
    };
  }, error);
}

test.describe('R2.0 설치 경계 — McpPanel 상태 표시', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('미설치 선택 모듈은 MCP_MODULE_NOT_INSTALLED 로 표시하고 거짓 연결을 만들지 않는다', async ({ page }) => {
    await installBoundaryTransport(page, {
      code: 'MCP_MODULE_NOT_INSTALLED',
      message:
        '선택 모듈(Office MCP Module)이 설치되어 있지 않습니다 — 표준 설치 경로에서 manifest.json 을 찾지 못했습니다.',
      recoverable: true,
      documentUnchanged: true,
      details: { searchedPaths: ['/home/user/.local/share/io.hd2lab.office/mcp-module'] },
    });
    await page.goto('/');
    await openMcpPanel(page);
    await expect(page.getByTestId('mcp-host-status')).toHaveAttribute('data-present', 'true');
    await expect(page.getByTestId('mcp-host-error')).toHaveCount(0);

    await page.getByTestId('mcp-toggle').click();

    const hostError = page.getByTestId('mcp-host-error');
    await expect(hostError).toBeVisible();
    await expect(hostError).toHaveAttribute('data-code', 'MCP_MODULE_NOT_INSTALLED');
    await expect(hostError).toContainText('선택 모듈(Office MCP Module)이 설치되어 있지 않습니다');
    await expect(page.getByTestId('mcp-host-status')).toHaveAttribute('data-code', 'MCP_MODULE_NOT_INSTALLED');
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'error');
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-code', 'MCP_MODULE_NOT_INSTALLED');
    await expect(page.getByTestId('mcp-feedback')).toContainText('MCP_MODULE_NOT_INSTALLED');
    // 거짓 연결·거짓 활성 없음.
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'NOT_REGISTERED');
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'disconnected');
  });

  test('SDK 비호환 오류도 코드·한국어 안내로 표시하고, 설치 후 새로고침하면 지워진다', async ({ page }) => {
    await installBoundaryTransport(page, {
      code: 'MCP_SDK_INCOMPATIBLE',
      message:
        'frozen MCPilot0001 SDK 버전이 선택 모듈의 호환 범위 밖입니다 — 호환되는 frozen SDK 를 사용하세요.',
      recoverable: true,
      documentUnchanged: true,
      details: { requiredRange: '>=0.1.0-alpha <0.2.0', actualVersion: '0.2.0' },
    });
    await page.goto('/');
    await openMcpPanel(page);
    await page.getByTestId('mcp-toggle').click();
    await expect(page.getByTestId('mcp-host-error')).toHaveAttribute('data-code', 'MCP_SDK_INCOMPATIBLE');
    await expect(page.getByTestId('mcp-host-error')).toContainText('frozen MCPilot0001 SDK');

    // 설치 완료를 흉내 낸다(같은 transport 가 정상 상태를 돌려줌) → 상태 새로고침.
    await page.evaluate(() => {
      (window as unknown as Record<string, unknown>)['__PKPILOT_IB_INSTALLED__'] = true;
    });
    await page.getByTestId('mcp-refresh').click();
    await expect(page.getByTestId('mcp-host-error')).toHaveCount(0);
    await expect(page.getByTestId('mcp-host-status')).toHaveAttribute('data-code', '');
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'info');
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'NOT_REGISTERED');
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'disconnected');
    expect(HEALTHY_STATUS.module.state).toBe('NOT_REGISTERED');
  });
});
