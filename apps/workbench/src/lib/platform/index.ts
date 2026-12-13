/**
 * 플랫폼 계층 공개 표면 (WO-0005B B505).
 *
 * App.tsx는 이 파일만 본다 — 런타임 분기(웹/데스크톱)는 여기서 한 번 정해진다.
 */
export type {
  DesktopBridge,
  FileAccessAdapter,
  FileAccessCapabilities,
  FileAccessKind,
  FileFilter,
  OpenRequest,
  OpenedFile,
  SaveConfirmation,
  SaveFailureReason,
  SaveOutcome,
  SavePicker,
  SaveRequest,
  WebFileAccessDeps,
} from './file-access';
export {
  OFFICE_EXTENSIONS,
  OFFICE_FILTERS,
  OFFICE_MIME,
  basenameOf,
  browserSavePicker,
  createDesktopFileAccess,
  createLazyDesktopFileAccess,
  createWebFileAccess,
  extensionOf,
  filtersFor,
  isOfficeFileName,
  isTauriRuntime,
  sha256Hex,
} from './file-access';
export { registerBeforeUnloadGuard, registerDesktopCloseGuard, closeFailureMessage, requestDesktopClose } from './close-guard';
