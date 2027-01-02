import { afterEach, describe, expect, it } from 'vitest';
import {
  base64ToUint8Array,
  checkExternalOfficeLock,
  detectExternalOffice,
  exportFromMacIWork,
  isTauriDesktop,
  onExternalOfficeFileChanged,
  onExternalOfficeLockChanged,
  openInExternalOffice,
  openMacQuickLook,
  safeSaveExternalOffice,
  uint8ArrayToBase64,
} from '../src/lib/external-office';

describe('external-office client', () => {
  const originalWindow = (globalThis as { window?: unknown }).window;

  afterEach(() => {
    if (originalWindow === undefined) {
      delete (globalThis as { window?: unknown }).window;
    } else {
      (globalThis as { window?: unknown }).window = originalWindow;
    }
  });

  it('isTauriDesktop() returns false in Node and plain browser windows, and true when Tauri globals exist', () => {
    delete (globalThis as { window?: unknown }).window;
    expect(isTauriDesktop()).toBe(false);

    (globalThis as { window?: unknown }).window = {};
    expect(isTauriDesktop()).toBe(false);

    (globalThis as { window?: unknown }).window = { __TAURI_INTERNALS__: {} };
    expect(isTauriDesktop()).toBe(true);

    (globalThis as { window?: unknown }).window = { __TAURI__: {} };
    expect(isTauriDesktop()).toBe(true);
  });

  it('provides safe browser fallbacks when not running in Tauri desktop', async () => {
    delete (globalThis as { window?: unknown }).window;

    const detected = await detectExternalOffice('pptx');
    expect(detected).toEqual({ os: 'web', apps: [] });

    const opened = await openInExternalOffice({
      filename: 'deck.pptx',
      kind: 'pptx',
      bytes: new Uint8Array([1, 2, 3]),
    });
    expect(opened).toBeNull();

    const lock = await checkExternalOfficeLock('/tmp/deck.pptx');
    expect(lock).toEqual({ locked: false, lockFile: null, reason: null });

    const saved = await safeSaveExternalOffice('/tmp/deck.pptx', new Uint8Array([4, 5, 6]));
    expect(saved).toEqual({
      status: 'unsupported',
      path: '/tmp/deck.pptx',
      stagedPath: null,
      reason: 'desktop_required',
    });

    const exported = await exportFromMacIWork({
      appName: 'Keynote',
      targetPath: '/tmp/out.pptx',
      kind: 'pptx',
    });
    expect(exported).toBeNull();

    const ql = await openMacQuickLook({
      filename: 'deck.pptx',
      bytesBase64: 'AQID',
    });
    expect(ql).toBeNull();

    const unlistenFile = await onExternalOfficeFileChanged(() => {});
    const unlistenLock = await onExternalOfficeLockChanged(() => {});
    expect(typeof unlistenFile).toBe('function');
    expect(typeof unlistenLock).toBe('function');
    expect(() => unlistenFile()).not.toThrow();
    expect(() => unlistenLock()).not.toThrow();
  });

  it('roundtrips bytes through base64 helpers', () => {
    const sample = new Uint8Array([0, 1, 2, 80, 75, 3, 4, 254, 255]);
    const encoded = uint8ArrayToBase64(sample);
    const decoded = base64ToUint8Array(encoded);
    expect(Array.from(decoded)).toEqual(Array.from(sample));
  });
});
