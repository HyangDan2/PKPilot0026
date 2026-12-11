/**
 * WO-0005B — Gate B5: File Access Adapter (B501·B505·B509·B510).
 *
 * 검증하는 것:
 *  1. 웹 어댑터(다운로드·파일 선택)와 데스크톱 어댑터(네이티브 대화상자·FS 플러그인)가
 *     **같은 계약**으로 열고 저장한다 — 바이트가 한 바이트도 바뀌지 않는다.
 *  2. 같은 문서를 두 어댑터로 열어 **같은 명령 시나리오**를 실행하면 관측값(값 다이제스트·
 *     리비전·exportDigest)이 전부 같고, 어댑터를 통해 저장된 파일의 sha256도 exportDigest와 같다.
 *  3. 데스크톱 설정(tauri.conf·capability)이 계약대로 제한되어 있다(스코프·CSP·번들).
 *
 * 실제 Tauri IPC/WebView 기동은 이 컨테이너에서 실행할 수 없다 — Gate B5 보고서에서
 * `NOT RUN`으로 분리한다. 여기서는 브리지 아래(= 어댑터)를 실제 파일 시스템으로 검증한다.
 */
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';

import { afterAll, describe, expect, it } from 'vitest';

import { DocxDocument } from '@pkpilot0026/docx';
import { observeParity, type ParityObservation } from '@pkpilot0026/core';
import { PptxDocument } from '@pkpilot0026/pptx';

import {
  OFFICE_FILTERS,
  OFFICE_MIME,
  basenameOf,
  createDesktopFileAccess,
  createWebFileAccess,
  extensionOf,
  filtersFor,
  isOfficeFileName,
  sha256Hex,
} from '../../apps/workbench/src/lib/platform/file-access';
import type {
  DesktopBridge,
  FileAccessAdapter,
  OpenedFile,
} from '../../apps/workbench/src/lib/platform/file-access';
import { compareRunners } from './parity/engine-parity';
import { PARITY_SCENARIOS } from './parity/scenarios';

const root = resolve(process.cwd(), 'fixtures');
const fixtures = {
  pptx: readFileSync(join(root, 'pptx/complex-deck.pptx')),
  docx: readFileSync(join(root, 'docx/complex-report.docx')),
} as const;

const tempRoots: string[] = [];
function tempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'pkpilot0026-b5-'));
  tempRoots.push(dir);
  return dir;
}

afterAll(() => {
  for (const dir of tempRoots) rmSync(dir, { recursive: true, force: true });
});

interface NodeBridgeState {
  readonly openPath: string | null;
  readonly savePath: string | null;
  readonly drops: Array<(paths: readonly string[]) => void>;
}

/** Tauri FS 플러그인 자리를 Node fs로 대신하는 브리지 — 경로 인자·바이트를 그대로 다룬다. */
function nodeBridge(state: NodeBridgeState): DesktopBridge {
  return {
    async openDialog() {
      return state.openPath;
    },
    async saveDialog(request) {
      return state.savePath === null ? null : state.savePath;
    },
    async readFile(path) {
      return new Uint8Array(readFileSync(path));
    },
    async writeFile(path, bytes) {
      writeFileSync(path, bytes);
    },
    basename: basenameOf,
    onDropPaths(listener) {
      state.drops.push(listener);
      return () => {
        const index = state.drops.indexOf(listener);
        if (index >= 0) state.drops.splice(index, 1);
      };
    },
  };
}

describe('B501·B505 — 어댑터 계약', () => {
  it('웹 어댑터: 파일 선택 → 바이트, 저장 → 다운로드, 다이제스트는 바이트의 sha256', async () => {
    const downloads: Array<{ bytes: Uint8Array; fileName: string; mediaType: string }> = [];
    const adapter = createWebFileAccess({
      download: (bytes, fileName, mediaType) => downloads.push({ bytes, fileName, mediaType }),
      pickFile: async () => ({ name: 'deck.pptx', bytes: new Uint8Array(fixtures.pptx) }),
    });

    expect(adapter.kind).toBe('web');
    expect(adapter.capabilities).toEqual({
      nativeDialog: false,
      pathIO: false,
      download: true,
      dragDropPaths: false,
    });
    expect(adapter.onDrop(() => {})).toBeNull();

    const opened = await adapter.open();
    expect(opened?.fileName).toBe('deck.pptx');
    expect(opened?.bytes.byteLength).toBe(fixtures.pptx.byteLength);

    const saved = await adapter.save({
      bytes: opened!.bytes,
      fileName: 'deck.pptx',
      mediaType: OFFICE_MIME.pptx,
      filters: filtersFor('deck.pptx'),
    });
    expect(saved.saved).toBe(true);
    expect(saved.digest).toBe(await sha256Hex(fixtures.pptx));
    expect(downloads).toHaveLength(1);
    expect(downloads[0]?.fileName).toBe('deck.pptx');
    expect(downloads[0]?.mediaType).toBe(OFFICE_MIME.pptx);
  });

  it('웹 어댑터: 취소하면 null이고 다운로드도 없다', async () => {
    const downloads: string[] = [];
    const adapter = createWebFileAccess({
      download: (_bytes, fileName) => downloads.push(fileName),
      pickFile: async () => null,
    });
    expect(await adapter.open()).toBeNull();
    expect(downloads).toHaveLength(0);
  });

  it('데스크톱 어댑터: 대화상자 경로를 FS 플러그인으로 읽고, 저장 경로에 원본 바이트를 쓴다', async () => {
    const dir = tempDir();
    const sourcePath = join(dir, 'complex-deck.pptx');
    writeFileSync(sourcePath, fixtures.pptx);
    const targetPath = join(dir, 'export.pptx');
    const state: NodeBridgeState = { openPath: sourcePath, savePath: targetPath, drops: [] };
    const adapter = createDesktopFileAccess(nodeBridge(state));

    expect(adapter.kind).toBe('desktop');
    expect(adapter.capabilities.nativeDialog).toBe(true);
    expect(adapter.capabilities.pathIO).toBe(true);

    const opened = await adapter.open({ title: '열기', filters: OFFICE_FILTERS });
    expect(opened?.fileName).toBe('complex-deck.pptx');
    expect(opened?.path).toBe(sourcePath);
    expect(opened?.bytes.byteLength).toBe(fixtures.pptx.byteLength);

    const saved = await adapter.save({
      bytes: opened!.bytes,
      fileName: 'export.pptx',
      mediaType: OFFICE_MIME.pptx,
    });
    expect(saved.saved).toBe(true);
    expect(saved.path).toBe(targetPath);
    expect(readFileSync(targetPath).equals(fixtures.pptx)).toBe(true);
    expect(saved.digest).toBe(await sha256Hex(readFileSync(targetPath)));
  });

  it('데스크톱 어댑터: 저장 취소는 파일을 만들지 않는다', async () => {
    const dir = tempDir();
    const state: NodeBridgeState = { openPath: null, savePath: null, drops: [] };
    const adapter = createDesktopFileAccess(nodeBridge(state));
    const saved = await adapter.save({ bytes: new Uint8Array([1, 2, 3]), fileName: 'x.xlsx', mediaType: OFFICE_MIME.xlsx });
    expect(saved.saved).toBe(false);
    expect(saved.digest).toBe(await sha256Hex(new Uint8Array([1, 2, 3])));
    expect(existsSync(join(dir, 'x.xlsx'))).toBe(false);
  });

  it('데스크톱 어댑터: OS 드롭 경로 중 Office 문서만 열고, 나머지는 무시한다', async () => {
    const dir = tempDir();
    const docPath = join(dir, 'report.docx');
    const notePath = join(dir, 'notes.txt');
    writeFileSync(docPath, fixtures.docx);
    writeFileSync(notePath, 'ignore me');
    const state: NodeBridgeState = { openPath: null, savePath: null, drops: [] };
    const adapter = createDesktopFileAccess(nodeBridge(state));
    const received: OpenedFile[] = [];
    const errors: unknown[] = [];
    const unsubscribe = adapter.onDrop(
      (file) => received.push(file),
      (cause) => errors.push(cause),
    );

    state.drops[0]!([notePath]);
    state.drops[0]!([docPath]);
    await new Promise((resolveTick) => setTimeout(resolveTick, 50));

    expect(errors).toHaveLength(0);
    expect(received).toHaveLength(1);
    expect(received[0]?.fileName).toBe('report.docx');
    expect(received[0]?.path).toBe(docPath);
    expect(received[0]?.bytes.byteLength).toBe(fixtures.docx.byteLength);
    unsubscribe?.();
    expect(state.drops).toHaveLength(0);
  });

  it('파일 이름 유틸 — 확장자·대상 필터·basename', () => {
    expect(extensionOf('A.PPTX')).toBe('pptx');
    expect(extensionOf('no-ext')).toBe('');
    expect(isOfficeFileName('/tmp/x/y.xlsx')).toBe(true);
    expect(isOfficeFileName('notes.md')).toBe(false);
    expect(basenameOf('/tmp/a/b/deck.pptx')).toBe('deck.pptx');
    expect(basenameOf('C:\\Users\\me\\Desktop\\deck.docx')).toBe('deck.docx');
    expect(filtersFor('deck.pptx')[0]).toEqual({ name: 'PPTX 파일', extensions: ['pptx'] });
  });
});

/* ── B509 — Web vs Desktop 실행 패리티 ─────────────────────────────── */

type Format = 'pptx' | 'docx';

async function observeThrough(
  adapter: FileAccessAdapter,
  format: Format,
  opened: OpenedFile,
  saveDir?: string,
): Promise<{ observations: ParityObservation[]; savedDigests: string[] }> {
  const scenarios = PARITY_SCENARIOS.filter((scenario) => scenario.format === format);
  const observations: ParityObservation[] = [];
  const savedDigests: string[] = [];
  for (const scenario of scenarios) {
    const session =
      format === 'pptx'
        ? PptxDocument.open(opened.bytes, { documentId: scenario.documentId, validatePackage: true })
        : DocxDocument.open(opened.bytes, { documentId: scenario.documentId, validatePackage: true });
    const observation = await observeParity(session, scenario, `${format}:${adapter.kind}`, adapter.capabilities.pathIO ? ['pathIO'] : ['download']);
    observations.push(observation);

    const bytes = await session.export();
    const fileName = `${scenario.scenarioId}.${format}`;
    const saved = await adapter.save({
      bytes,
      fileName,
      mediaType: format === 'pptx' ? OFFICE_MIME.pptx : OFFICE_MIME.docx,
    });
    expect(saved.saved).toBe(true);
    expect(saved.digest).toBe(observation.exportDigest);
    savedDigests.push(saved.digest);
    // 실제 저장된 바이트를 다시 읽어 다이제스트를 확인한다(웹은 캡처, 데스크톱은 디스크).
    if (saveDir !== undefined && saved.path !== undefined) {
      expect(await sha256Hex(readFileSync(saved.path))).toBe(observation.exportDigest);
    }
  }
  return { observations, savedDigests };
}

describe('B509 — File Access Adapter Web/Desktop 패리티', () => {
  for (const format of ['pptx', 'docx'] as const) {
    it(`${format}: 같은 명령·같은 exportDigest·같은 저장 바이트`, async () => {
      const dir = tempDir();
      const sourcePath = join(dir, `fixture.${format}`);
      writeFileSync(sourcePath, fixtures[format]);

      const downloadBytes: Uint8Array[] = [];
      const web = createWebFileAccess({
        download: (bytes) => downloadBytes.push(bytes),
        pickFile: async () => ({ name: `fixture.${format}`, bytes: new Uint8Array(fixtures[format]) }),
      });
      const desktop = createDesktopFileAccess(
        nodeBridge({ openPath: sourcePath, savePath: join(dir, 'saved.bin'), drops: [] }),
      );

      const webOpened = await web.open();
      const desktopOpened = await desktop.open();
      expect(webOpened).not.toBeNull();
      expect(desktopOpened).not.toBeNull();

      const webRun = await observeThrough(web, format, webOpened!);
      const desktopRun = await observeThrough(desktop, format, desktopOpened!, dir);

      expect(webRun.savedDigests).toEqual(desktopRun.savedDigests);

      const comparison = compareRunners({ web: webRun.observations, desktop: desktopRun.observations });
      expect(comparison.pass).toBe(true);
      for (const verdict of Object.values(comparison.scenarios)) {
        expect(verdict).toMatchObject({ pass: true, differences: 0 });
      }
      // 저장된 바이트도 웹(캡처)과 데스크톱(디스크)이 같다 — 다이제스트까지 동일.
      expect(await Promise.all(downloadBytes.map((bytes) => sha256Hex(bytes)))).toEqual(webRun.savedDigests);
      expect(readFileSync(join(dir, 'saved.bin')).byteLength).toBe(downloadBytes[downloadBytes.length - 1]?.byteLength);
    });
  }
});

/* ── B502·B504 — 데스크톱 설정 계약 ───────────────────────────────── */

describe('B502·B504 — Tauri 설정', () => {
  const configPath = resolve(process.cwd(), 'apps/desktop/src-tauri/tauri.conf.json');
  const capabilityPath = resolve(process.cwd(), 'apps/desktop/src-tauri/capabilities/default.json');
  const config = JSON.parse(readFileSync(configPath, 'utf8')) as Record<string, any>;
  const capability = JSON.parse(readFileSync(capabilityPath, 'utf8')) as Record<string, any>;

  it('웹과 같은 번들을 쓰고, 번들이 켜져 있으며, 아이콘이 준비돼 있다', () => {
    expect(config['build']['frontendDist']).toBe('../../workbench/dist');
    expect(config['bundle']['active']).toBe(true);
    expect(config['app']['windows'][0]['label']).toBe('main');
    for (const icon of config['bundle']['icon'] as string[]) {
      expect(() => readFileSync(resolve(process.cwd(), 'apps/desktop/src-tauri', icon))).not.toThrow();
    }
  });

  it('CSP는 자기 자산·IPC만 허용하고 eval을 열지 않는다', () => {
    const csp = String(config['app']['security']['csp']);
    expect(csp).toContain("default-src 'self'");
    expect(csp).toContain('connect-src ipc: http://ipc.localhost');
    expect(csp).not.toContain('unsafe-eval');
    expect(csp).not.toMatch(/https?:\/\/(?!ipc\.localhost)/);
  });

  it('파일 권한은 대화상자 + 사용자 문서 폴더 스코프로 제한된다', () => {
    const permissions = capability['permissions'] as Array<string | { identifier: string; allow?: Array<{ path: string }> }>;
    const identifiers = permissions.map((entry) => (typeof entry === 'string' ? entry : entry.identifier));
    expect(identifiers).toContain('dialog:allow-open');
    expect(identifiers).toContain('dialog:allow-save');
    expect(identifiers).toContain('fs:allow-read-file');
    expect(identifiers).toContain('fs:allow-write-file');
    const scope = permissions.find((entry) => typeof entry !== 'string' && entry.identifier === 'fs:scope');
    const allowed = (scope as { allow?: Array<{ path: string }> } | undefined)?.allow?.map((entry) => entry.path) ?? [];
    expect(allowed.sort()).toEqual(['$DESKTOP/**', '$DOCUMENT/**', '$DOWNLOAD/**']);
    // 전체 홈·루트를 여는 스코프는 금지 — 이 앱에 그런 권한은 필요 없다.
    for (const path of allowed) {
      expect(path).not.toMatch(/^\$HOME|^\$ROOT|^\*\*$/);
    }
  });
});
