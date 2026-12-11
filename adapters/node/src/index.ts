/**
 * `@pkpilot0026/node-adapter` — Node.js 런타임 어댑터 (WO-0005A A501).
 *
 * Common Engine은 파일 시스템을 모른다. 이 어댑터가 유일한 Node 표면이다:
 *
 *  - 경로 → `Uint8Array` 읽기, `Uint8Array` → 경로 쓰기 (`node:fs/promises`)
 *  - 포맷 판별(OPC 메인 파트)과 엔진 선택
 *  - Headless 호출(`@pkpilot0026/core`의 `invokeFunction`/`runHeadlessPlan`)에 IO를 붙임
 *  - 런타임 실패를 `RuntimeErrorReport`로 구조화(엔진 오류 코드와 구분)
 *
 * 문서 연산 로직은 **없다**. 생성은 `@pkpilot0026/pptx/create`·`@pkpilot0026/docx/create`,
 * 편집은 각 엔진의 `DocumentSession`에 위임한다. 브라우저 어댑터(Workbench)도 같은
 * `RuntimeAdapter` 계약을 만족하므로 실행 경로가 갈라지지 않는다.
 */

import { readFile, stat as statFile, writeFile } from 'node:fs/promises';

import {
  isErrorCode,
  runtimeError,
  type DocumentFormat,
  type DocumentSession,
  type ErrorCode,
  type HeadlessInvocation,
  type HeadlessInvocationResult,
  type HeadlessPlan,
  type HeadlessPlanResult,
  type OfficeEngine,
  type RuntimeAdapter,
  type RuntimeCapabilities,
  type RuntimeErrorReport,
  type RuntimeIO,
} from '@pkpilot0026/contracts';
import { invokeFunction, runHeadlessPlan, sha256Hex } from '@pkpilot0026/core';
import { DocxDocument, docxEngine } from '@pkpilot0026/docx';
import { createDocx, type CreateDocxSpec } from '@pkpilot0026/docx/create';
import { OoxmlPackage } from '@pkpilot0026/opc';
import { PptxDocument, pptxEngine } from '@pkpilot0026/pptx';
import { createPptx, type CreatePptxSpec } from '@pkpilot0026/pptx/create';

export const NODE_CAPABILITIES: RuntimeCapabilities = {
  readPath: true,
  writePath: true,
  nativeFileDialog: false,
  download: false,
  worker: true,
};

/** Node IO — 실패는 그대로 던지고, 호출부가 `describeRuntimeFailure`로 구조화한다. */
export const nodeIO: RuntimeIO = {
  read: async (path) => new Uint8Array(await readFile(path)),
  write: async (path, bytes) => {
    await writeFile(path, bytes);
  },
  stat: async (path) => {
    try {
      const info = await statFile(path);
      return { exists: info.isFile(), bytes: info.size };
    } catch {
      return { exists: false, bytes: 0 };
    }
  },
};

/** 엔진 레지스트리 — 런타임이 싣는 Common Engine. 포맷별로 다른 엔진을 만들지 않는다. */
export const NODE_ENGINES: Readonly<Partial<Record<DocumentFormat, OfficeEngine>>> = {
  pptx: pptxEngine,
  docx: docxEngine,
};

/** OPC 메인 파트로 포맷을 판별한다 — 확장자가 아니라 내용이 기준이다. */
export function detectFormat(bytes: Uint8Array): DocumentFormat | null {
  const pkg = OoxmlPackage.open(bytes, { validate: false });
  if (pkg.has('ppt/presentation.xml')) return 'pptx';
  if (pkg.has('word/document.xml')) return 'docx';
  if (pkg.has('xl/workbook.xml')) return 'xlsx';
  return null;
}

/**
 * Node 런타임 어댑터 인스턴스. `engines`에 XLSX가 없는 것은 이 어댑터가 A의 엔진만
 * 싣기 때문이다 — 없는 능력을 흉내내지 않고 `formats()`로 정직하게 보고한다.
 */
export const nodeRuntime: RuntimeAdapter = {
  kind: 'node',
  capabilities: NODE_CAPABILITIES,
  engines: NODE_ENGINES,
  io: nodeIO,
  formats() {
    return Object.keys(NODE_ENGINES).filter((key): key is DocumentFormat => key === 'pptx' || key === 'docx');
  },
  async open(format, input, options) {
    const engine = NODE_ENGINES[format];
    if (!engine) {
      throw Object.assign(new Error(`Node 어댑터에 ${format} 엔진이 없다`), { runtimeCode: 'RUNTIME_UNSUPPORTED_FORMAT' });
    }
    return engine.open(input, options);
  },
};

/* ------------------------------------------------------------------------- */
/* 오류 구조화 (A506)                                                         */
/* ------------------------------------------------------------------------- */

const IO_CODES: Readonly<Record<string, 'RUNTIME_IO_NOT_FOUND' | 'RUNTIME_IO_DENIED' | 'RUNTIME_IO_INVALID'>> = {
  ENOENT: 'RUNTIME_IO_NOT_FOUND',
  ENOTDIR: 'RUNTIME_IO_NOT_FOUND',
  EACCES: 'RUNTIME_IO_DENIED',
  EPERM: 'RUNTIME_IO_DENIED',
  EISDIR: 'RUNTIME_IO_INVALID',
  EINVAL: 'RUNTIME_IO_INVALID',
  ENAMETOOLONG: 'RUNTIME_IO_INVALID',
};

/**
 * 임의 예외를 런타임 보고로 바꾼다.
 *
 * 엔진 오류(`code`가 계약 `ErrorCode`)는 `stage:'engine'` + `engineCode`로 감싸고,
 * 파일 시스템 오류는 `RUNTIME_IO_*`로 옮긴다. 둘을 섞지 않는 것이 A506의 요점이다.
 */
export function describeRuntimeFailure(error: unknown, runtime: 'node' | 'browser' | 'worker' = 'node'): RuntimeErrorReport {
  const candidate = error as { code?: unknown; message?: unknown; runtimeCode?: unknown } | undefined;
  const message = error instanceof Error ? error.message : String(error);
  // 컨테이너를 열 수 없는 경우는 포맷 단계다(엔진이 문서를 본 적이 없다). 원인 코드는 보존한다.
  if (candidate?.code === 'INVALID_PACKAGE') {
    return runtimeError('RUNTIME_INVALID_CONTAINER', message, runtime, {
      stage: 'format',
      engineCode: 'INVALID_PACKAGE',
    });
  }
  if (typeof candidate?.runtimeCode === 'string' && candidate.runtimeCode.startsWith('RUNTIME_')) {
    return runtimeError(candidate.runtimeCode as 'RUNTIME_UNSUPPORTED_FORMAT', message, runtime);
  }
  if (typeof candidate?.code === 'string' && IO_CODES[candidate.code]) {
    return runtimeError(IO_CODES[candidate.code]!, message, runtime);
  }
  if (typeof candidate?.code === 'string' && isErrorCode(candidate.code)) {
    return runtimeError('RUNTIME_INTERNAL', message, runtime, {
      stage: 'engine',
      engineCode: candidate.code as ErrorCode,
    });
  }
  return runtimeError('RUNTIME_INTERNAL', message, runtime);
}

/* ------------------------------------------------------------------------- */
/* 파일 단위 API                                                              */
/* ------------------------------------------------------------------------- */

export interface OpenedFile {
  path: string;
  format: DocumentFormat;
  session: DocumentSession;
  bytes: number;
}

/** 파일을 열고 엔진 세션을 만든다. 실패는 `RuntimeFileError`. */
export async function openDocumentFile(path: string, options: { validatePackage?: boolean } = {}): Promise<OpenedFile> {
  const bytes = await nodeIO.read(path);
  const format = detectFormat(bytes);
  if (format === null) throw new RuntimeFileError('pptx·docx가 아니다(OPC 메인 파트를 찾지 못함)', 'RUNTIME_UNSUPPORTED_FORMAT');
  if (format === 'xlsx') {
    throw new RuntimeFileError('이 어댑터에는 XLSX 엔진이 없다(Pickle B 소유)', 'RUNTIME_UNSUPPORTED_FORMAT');
  }
  const session =
    format === 'pptx'
      ? PptxDocument.open(bytes, options.validatePackage === undefined ? {} : { validatePackage: options.validatePackage })
      : DocxDocument.open(bytes, options.validatePackage === undefined ? {} : { validatePackage: options.validatePackage });
  return { path, format, session, bytes: bytes.length };
}

/** 어댑터가 직접 던지는 런타임 오류(엔진 오류와 구분되는 코드를 갖는다). */
export class RuntimeFileError extends Error {
  readonly runtimeCode: 'RUNTIME_IO_NOT_FOUND' | 'RUNTIME_IO_DENIED' | 'RUNTIME_IO_INVALID' | 'RUNTIME_UNSUPPORTED_FORMAT' | 'RUNTIME_UNAVAILABLE' | 'RUNTIME_INTERNAL';

  constructor(message: string, runtimeCode: RuntimeFileError['runtimeCode']) {
    super(message);
    this.name = 'RuntimeFileError';
    this.runtimeCode = runtimeCode;
  }
}

export interface CreateFileSpec {
  format: 'pptx' | 'docx';
  title?: string;
  /** 생성기는 자기 입력 스키마로 검증한다(A504) — 여기서는 전달만 한다. */
  slides?: CreatePptxSpec['slides'];
  paragraphs?: CreateDocxSpec['paragraphs'];
}

/** 새 문서를 만들어 파일로 쓴다. 생성 로직은 엔진 엔트리에만 있다. */
export async function createDocumentFile(path: string, spec: CreateFileSpec): Promise<{ path: string; format: 'pptx' | 'docx'; bytes: number; sha256: string }> {
  const bytes =
    spec.format === 'pptx'
      ? await createPptx({
          ...(spec.title !== undefined ? { title: spec.title } : {}),
          ...(spec.slides !== undefined ? { slides: spec.slides } : {}),
        })
      : await createDocx({
          ...(spec.title !== undefined ? { title: spec.title } : {}),
          ...(spec.paragraphs !== undefined ? { paragraphs: spec.paragraphs } : {}),
        });
  await nodeIO.write(path, bytes);
  return { path, format: spec.format, bytes: bytes.length, sha256: sha256Hex(bytes) };
}

/** 문서를 파일로 내보낸다. 변경이 없으면 원본 바이트 그대로(No-op 보존). */
export async function exportDocumentFile(session: DocumentSession, outPath: string): Promise<{ path: string; bytes: number }> {
  const bytes = await session.export();
  await nodeIO.write(outPath, bytes);
  return { path: outPath, bytes: bytes.length };
}

/** 파일에 headless 호출 하나를 실행한다. `out`이 있으면 성공 시에만 쓴다. */
export async function invokeOnFile(
  path: string,
  invocation: HeadlessInvocation,
  options: { out?: string } = {},
): Promise<{ opened: OpenedFile; result: HeadlessInvocationResult; written: { path: string; bytes: number } | null }> {
  const opened = await openDocumentFile(path);
  const result = await invokeFunction(opened.session, invocation);
  let written: { path: string; bytes: number } | null = null;
  if (options.out && result.ok) written = await exportDocumentFile(opened.session, options.out);
  return { opened, result, written };
}

/** 파일에 headless 계획을 실행한다(순차 호출 → 선택적 내보내기). */
export async function runPlanOnFile(
  path: string,
  plan: HeadlessPlan,
  options: { out?: string; stopOnFailure?: boolean } = {},
): Promise<{ opened: OpenedFile; plan: HeadlessPlanResult; written: { path: string; bytes: number } | null }> {
  const opened = await openDocumentFile(path);
  const result = await runHeadlessPlan(opened.session, plan, {
    ...(options.stopOnFailure !== undefined ? { stopOnFailure: options.stopOnFailure } : {}),
  });
  let written: { path: string; bytes: number } | null = null;
  if (options.out) {
    const bytes = result.bytes ?? (await opened.session.export());
    await nodeIO.write(options.out, bytes);
    written = { path: options.out, bytes: bytes.length };
  }
  const { bytes: _bytes, ...rest } = result;
  void _bytes;
  return { opened, plan: rest, written };
}
