#!/usr/bin/env node
/**
 * `hd2lab-office` — Office Engine 최소 CLI (WO-0001A A110 → WO-0002A 확장).
 *
 * 문서 연산 로직은 여기에 없다. 전부 `@pkpilot0026/pptx`·`@pkpilot0026/docx`의 계약 함수로
 * 위임하고, 이 파일은 파일 읽기/쓰기와 JSON 출력·종료 코드만 담당한다(Node 전용 표면).
 *
 *   hd2lab-office catalog
 *   hd2lab-office inspect <file.pptx|file.docx>
 *   hd2lab-office slides <file.pptx> [--slide N]
 *   hd2lab-office find <file.pptx> <text> [--slide N] [--shape ID]
 *   hd2lab-office replace <file.pptx> <find> <replace> [--out FILE] [--slide N]
 *   hd2lab-office exec <file> <functionId> [--request JSON | --request-file PATH] [--out FILE]
 *   hd2lab-office refs <file> [--kind K]
 *   hd2lab-office resolve <file> <ref>
 *   hd2lab-office create <out> [--format pptx|docx] [--title T]
 */

import { readFile, writeFile } from 'node:fs/promises';

import { CONTRACT_VERSION, type ResolvedObjectReference } from '@pkpilot0026/contracts';
import {
  PPTX_CAPABILITY,
  PPTX_FUNCTIONS,
  PPTX_MANIFEST,
  PptxDocument,
  validatePptxManifest,
} from '@pkpilot0026/pptx';
import { createPptx } from '@pkpilot0026/pptx/create';
import { DOCX_CAPABILITY, DOCX_FUNCTIONS, DOCX_MANIFEST, DocxDocument, validateDocxManifest } from '@pkpilot0026/docx';
import { createDocx } from '@pkpilot0026/docx/create';
import { OoxmlPackage } from '@pkpilot0026/opc';
import {
  combineManifests,
  errorContractDigest,
  functionInventory,
  invokeFunction,
  manifestFunction,
  sha256Hex,
  summarizeDocument,
  validateSchema,
} from '@pkpilot0026/core';
import { toolListJson } from '@pkpilot0026/mcp-adapter';

export const EXIT = {
  ok: 0,
  usage: 64,
  failure: 65,
  internal: 70,
} as const;

const USAGE = `hd2lab-office — Office Standalone CLI

  catalog                              계약 함수 카탈로그(JSON)
  functions [--format pptx|docx]       함수 인벤토리(스키마 id 포함, 파일 불필요)
  manifest [--out FILE] [--compact]    함수 스키마 manifest(JSON Schema export, A504)
  schema <functionId> [--request JSON] 함수 입력·출력 스키마(+요청 검증 결과)
  tools                                Agent/MCP 도구 기술자(tools/list 본문)
  export <file> --out FILE             문서 내보내기(변경 없으면 원본 그대로)
  inspect <file>                       문서 인벤토리 요약(JSON, pptx/docx 자동 판별)
  slides <file.pptx> [--slide N]       슬라이드·도형 조회(JSON)
  find <file.pptx> <text> [--slide N] [--shape ID]
  replace <file.pptx> <find> <replace> [--out FILE] [--slide N]
  exec <file> <functionId> [--request JSON | --request-file PATH] [--out FILE]
  refs <file> [--kind K]               Stable Object Reference 목록
  resolve <file> <ref>                 참조 해석(현재 문서 기준)
  check <file> <ref>                   참조 수명주기 판정(valid/moved/invalidated)
  capability <file>                    함수·Capability·미지원 인벤토리
  layout <file.pptx> [--slide N]       마스터·레이아웃·테마·placeholder
  chart <file.pptx> [--slide N]        차트·시리즈 캐시
  template <file> inspect|fill         템플릿 토큰 조회/치환(--request JSON)
  batch <file> --request-file PATH     배치 실행(원자성·충돌 검사)
  tx <file> run --request-file PATH    트랜잭션 실행(begin→apply→commit/abort)
  create <out> [--format pptx|docx] [--title T]
`;

interface Args {
  positional: string[];
  flags: Record<string, string>;
}

export function parseArgs(argv: string[]): Args {
  const positional: string[] = [];
  const flags: Record<string, string> = {};
  for (let i = 0; i < argv.length; i += 1) {
    const token = argv[i]!;
    if (token.startsWith('--')) {
      const key = token.slice(2);
      const next = argv[i + 1];
      if (next === undefined || next.startsWith('--')) {
        flags[key] = 'true';
      } else {
        flags[key] = next;
        i += 1;
      }
    } else {
      positional.push(token);
    }
  }
  return { positional, flags };
}

function numberFlag(flags: Record<string, string>, key: string): number | undefined {
  const raw = flags[key];
  if (raw === undefined) return undefined;
  const value = Number(raw);
  return Number.isInteger(value) ? value : undefined;
}

function print(value: unknown): void {
  process.stdout.write(`${JSON.stringify(value, null, 2)}\n`);
}

/**
 * 사용법 오류 — 구조화 출력(A502 "Structured Error Output"). 엔진 오류 코드와 섞지 않기
 * 위해 `CLI_USAGE`를 쓰고 종료 코드 64로 끝낸다.
 */
function usageError(message: string): number {
  print({ ok: false, error: { code: 'CLI_USAGE', message, stage: 'request' } });
  process.stderr.write(`${message}\n`);
  return EXIT.usage;
}

const MANIFESTS = [PPTX_MANIFEST, DOCX_MANIFEST] as const;

function pickManifests(format: string | undefined) {
  if (format === undefined) return MANIFESTS;
  const found = MANIFESTS.filter((manifest) => manifest.format === format);
  if (found.length === 0) throw Object.assign(new Error(`알 수 없는 포맷: ${format}`), { code: 'CLI_USAGE' });
  return found;
}

function pickManifest(format: string | undefined) {
  const [manifest] = pickManifests(format);
  return manifest!;
}

type Session = PptxDocument | DocxDocument;

function detectFormat(pkg: OoxmlPackage): 'pptx' | 'docx' | null {
  const main = pkg.mainDocumentPart();
  if (main === 'ppt/presentation.xml' || pkg.has('ppt/presentation.xml')) return 'pptx';
  if (main === 'word/document.xml' || pkg.has('word/document.xml')) return 'docx';
  return null;
}

function describeInventory(session: Session): Record<string, unknown> {
  const inventory = session.inspect();
  const counts: Record<string, number> = {};
  for (const entry of inventory.objects) {
    counts[entry.object.kind] = (counts[entry.object.kind] ?? 0) + 1;
  }
  return {
    ok: true,
    format: inventory.format,
    documentId: inventory.identity.documentId,
    revision: inventory.revision.revision,
    bytes: inventory.identity.byteLength,
    parts: inventory.parts.length,
    objects: counts,
    validation: { ok: inventory.validation.ok, errors: inventory.validation.errors, warnings: inventory.validation.warnings },
    unsupported: inventory.unsupported.map((entry) => ({ feature: entry.feature, action: entry.action })),
  };
}

function describeRefs(session: Session, kind: string | undefined): Array<Record<string, unknown>> {
  return session
    .inspect()
    .objects.filter((entry) => (kind === undefined ? true : entry.object.kind === kind))
    .filter((entry) => entry.ref !== undefined)
    .map((entry) => ({
      kind: entry.object.kind,
      partName: entry.object.partName,
      text: entry.text?.slice(0, 80) ?? null,
      ref: entry.ref,
    }));
}

async function openSession(file: string): Promise<{ session: Session; format: 'pptx' | 'docx' }> {
  const bytes = new Uint8Array(await readFile(file));
  const pkg = OoxmlPackage.open(bytes, { validate: false });
  const format = detectFormat(pkg);
  if (format === 'pptx') return { session: PptxDocument.open(bytes), format };
  if (format === 'docx') return { session: DocxDocument.open(bytes), format };
  throw Object.assign(new Error('PPTX도 DOCX도 아니다'), { code: 'INVALID_PACKAGE' });
}

function parseRequest(flags: Record<string, string>, raw: string | undefined): unknown {
  const inline = flags['request'];
  const file = flags['request-file'];
  if (inline !== undefined) return JSON.parse(inline);
  if (file !== undefined) return readFile(file, 'utf8').then((text) => JSON.parse(text));
  if (raw !== undefined) return JSON.parse(raw);
  return {};
}

export async function run(argv: string[]): Promise<number> {
  const { positional, flags } = parseArgs(argv);
  const [command, ...rest] = positional;

  if (command === undefined || command === 'help' || flags['help'] === 'true') {
    process.stdout.write(USAGE);
    return command === undefined ? EXIT.usage : EXIT.ok;
  }

  if (command === 'catalog') {
    print({
      contractVersion: CONTRACT_VERSION,
      capabilities: { pptx: PPTX_CAPABILITY, docx: DOCX_CAPABILITY },
      functions: [...PPTX_FUNCTIONS, ...DOCX_FUNCTIONS],
      errorContractDigest: errorContractDigest(),
      manifestDigests: { pptx: PPTX_MANIFEST.digest, docx: DOCX_MANIFEST.digest },
    });
    return EXIT.ok;
  }

  if (command === 'functions') {
    const manifest = pickManifest(flags['format']);
    print({
      ok: true,
      contractVersion: CONTRACT_VERSION,
      format: manifest.format,
      manifestDigest: manifest.digest,
      functions: manifest.functions.map((entry) => ({
        functionId: entry.functionId,
        version: entry.version,
        namespace: entry.namespace,
        displayName: entry.displayName,
        inputSchemaId: entry.input.schemaId,
        outputSchemaId: entry.output.schemaId,
        outputKind: entry.outputKind,
        errorCodes: entry.errorCodes,
        preservation: entry.preservation,
        creates: entry.creates,
      })),
    });
    return EXIT.ok;
  }

  if (command === 'manifest') {
    const bundle = combineManifests([PPTX_MANIFEST, DOCX_MANIFEST]);
    const payload = flags['format'] === undefined ? bundle : pickManifest(flags['format']);
    const text = JSON.stringify(payload, null, flags['compact'] === 'true' ? 0 : 2);
    const out = flags['out'];
    if (out) {
      await writeFile(out, `${text}\n`);
      print({
        ok: true,
        out,
        bytes: text.length + 1,
        digest: sha256Hex(Buffer.from(text, 'utf8')),
        formats: bundle.formats,
        validation: {
          pptx: validatePptxManifest().ok,
          docx: validateDocxManifest().ok,
        },
      });
      return EXIT.ok;
    }
    process.stdout.write(`${text}\n`);
    return EXIT.ok;
  }

  if (command === 'schema') {
    const functionId = rest[0];
    if (functionId === undefined) {
      return usageError('schema: functionId가 필요하다');
    }
    const entry = manifestFunction(PPTX_MANIFEST, functionId) ?? manifestFunction(DOCX_MANIFEST, functionId);
    if (!entry) {
      print({ ok: false, error: { code: 'UNSUPPORTED_FEATURE', message: `${functionId} 함수가 카탈로그에 없다` } });
      return EXIT.failure;
    }
    let request: unknown = undefined;
    try {
      if (flags['request'] !== undefined) request = JSON.parse(flags['request']);
      else if (flags['request-file'] !== undefined) request = JSON.parse(await readFile(flags['request-file'], 'utf8'));
    } catch (error) {
      return usageError(`schema: 요청 JSON을 읽을 수 없다: ${error instanceof Error ? error.message : String(error)}`);
    }
    const validation =
      request === undefined ? null : validateSchema(request, entry.input.schema);
    print({
      ok: validation === null ? true : validation.ok,
      function: entry,
      ...(validation === null ? {} : { requestValidation: validation }),
    });
    return validation === null || validation.ok ? EXIT.ok : EXIT.failure;
  }

  if (command === 'tools') {
    const list = toolListJson(pickManifests(flags['format']));
    print({ ok: true, contractVersion: CONTRACT_VERSION, toolCount: list.count, digest: list.digest, tools: list.tools });
    return EXIT.ok;
  }

  if (command === 'create') {
    const out = rest[0];
    if (!out) {
      process.stderr.write('create: 출력 파일 경로가 필요하다\n');
      return EXIT.usage;
    }
    const format = flags['format'] ?? (out.endsWith('.docx') ? 'docx' : 'pptx');
    if (format === 'docx') {
      const bytes = await createDocx({
        ...(flags['title'] ? { title: flags['title'] } : {}),
        paragraphs: [
          { text: flags['title'] ?? 'Office Standalone', heading: true },
          { text: '이 문서는 hd2lab-office가 생성했다.' },
        ],
      });
      await writeFile(out, bytes);
      print({ ok: true, format: 'docx', out, bytes: bytes.length });
      return EXIT.ok;
    }
    if (format !== 'pptx') {
      process.stderr.write(`create: 지원하지 않는 포맷 ${format}\n`);
      return EXIT.usage;
    }
    const bytes = await createPptx({
      ...(flags['title'] ? { title: flags['title'] } : {}),
      slides: [{ title: flags['title'] ?? 'Office Standalone', bullets: ['첫 번째 항목', '두 번째 항목'] }],
    });
    await writeFile(out, bytes);
    print({ ok: true, format: 'pptx', out, bytes: bytes.length });
    return EXIT.ok;
  }

  if (
    ![
      'inspect',
      'slides',
      'find',
      'replace',
      'exec',
      'refs',
      'resolve',
      'check',
      'capability',
      'layout',
      'chart',
      'template',
      'batch',
      'tx',
      'export',
    ].includes(command)
  ) {
    process.stderr.write(`알 수 없는 명령: ${command}\n${USAGE}`);
    return EXIT.usage;
  }

  const file = rest[0];
  if (!file) {
    process.stderr.write(`${command}: 입력 파일 경로가 필요하다\n`);
    return EXIT.usage;
  }

  let session: Session;
  let format: 'pptx' | 'docx';
  try {
    const opened = await openSession(file);
    session = opened.session;
    format = opened.format;
  } catch (error) {
    print({
      ok: false,
      error: {
        code: (error as { code?: string }).code ?? 'INTERNAL',
        message: error instanceof Error ? error.message : String(error),
      },
    });
    return EXIT.failure;
  }

  if (command === 'export') {
    const out = flags['out'];
    if (!out) return usageError('export: --out 경로가 필요하다');
    const bytes = await session.export();
    await writeFile(out, bytes);
    print({
      ok: true,
      out,
      bytes: bytes.length,
      sha256: sha256Hex(bytes),
      revision: session.revision.revision,
      changed: bytes.length !== session.identity.byteLength || sha256Hex(bytes) !== session.identity.contentHash.replace('sha256:', ''),
    });
    return EXIT.ok;
  }

  if (command === 'inspect') {
    const summary = describeInventory(session);
    print(summary);
    return (summary['validation'] as { ok: boolean }).ok ? EXIT.ok : EXIT.failure;
  }

  if (command === 'slides') {
    if (format !== 'pptx') {
      process.stderr.write('slides: PPTX 파일에만 쓸 수 있다\n');
      return EXIT.usage;
    }
    const slideIndex = numberFlag(flags, 'slide');
    const result = (session as PptxDocument).inspectSlides({ ...(slideIndex ? { slideIndex } : {}) });
    print(result.ok ? { ok: true, value: result.value } : { ok: false, error: result.error });
    return result.ok ? EXIT.ok : EXIT.failure;
  }

  if (command === 'find') {
    if (format !== 'pptx') {
      process.stderr.write('find: PPTX 파일에만 쓸 수 있다(현재 범위)\n');
      return EXIT.usage;
    }
    const text = rest[1];
    if (text === undefined) {
      process.stderr.write('find: 검색어가 필요하다\n');
      return EXIT.usage;
    }
    const slideIndex = numberFlag(flags, 'slide');
    const result = (session as PptxDocument).findText({
      text,
      ...(slideIndex ? { slideIndex } : {}),
      ...(flags['shape'] ? { shapeId: flags['shape'] } : {}),
    });
    print(result.ok ? { ok: true, value: result.value } : { ok: false, error: result.error });
    return result.ok ? EXIT.ok : EXIT.failure;
  }

  if (command === 'replace') {
    if (format !== 'pptx') {
      process.stderr.write('replace: PPTX 파일에만 쓸 수 있다(현재 범위)\n');
      return EXIT.usage;
    }
    const find = rest[1];
    const replace = rest[2] ?? '';
    if (find === undefined) {
      process.stderr.write('replace: 찾을 문자열이 필요하다\n');
      return EXIT.usage;
    }
    const slideIndex = numberFlag(flags, 'slide');
    const result = (session as PptxDocument).replaceText({
      find,
      replace,
      ...(slideIndex ? { slideIndex } : {}),
    });
    if (!result.ok) {
      print({ ok: false, error: result.error });
      return EXIT.failure;
    }
    const out = flags['out'];
    if (out) await writeFile(out, await session.export());
    print({
      ok: true,
      replacements: result.value.replacements.length,
      skipped: result.value.skipped.length,
      partsChanged: result.meta.changedParts,
      revision: result.meta.revisionAfter,
      ...(out ? { out } : {}),
    });
    return EXIT.ok;
  }

  if (command === 'refs') {
    print({ ok: true, refs: describeRefs(session, flags['kind']) });
    return EXIT.ok;
  }

  if (command === 'resolve') {
    const ref = rest[1];
    if (ref === undefined) {
      process.stderr.write('resolve: 참조 문자열이 필요하다\n');
      return EXIT.usage;
    }
    const resolved: ResolvedObjectReference = (session as PptxDocument).resolveReference(ref);
    print({ ok: resolved.found, value: resolved });
    return resolved.found ? EXIT.ok : EXIT.failure;
  }

  if (command === 'check') {
    const ref = rest[1];
    if (ref === undefined) {
      process.stderr.write('check: 참조 문자열이 필요하다\n');
      return EXIT.usage;
    }
    const checked = (session as PptxDocument).referenceCheck(ref);
    print({ ok: checked.found, value: checked });
    return checked.found ? EXIT.ok : EXIT.failure;
  }

  if (command === 'capability') {
    const inventory = (session as PptxDocument).capabilityInventory();
    print({ ok: true, value: inventory, functionCount: functionInventory(session)?.length ?? null });
    return EXIT.ok;
  }

  if (command === 'layout' || command === 'chart') {
    if (format !== 'pptx') {
      process.stderr.write(`${command}: PPTX 파일에만 쓸 수 있다\n`);
      return EXIT.usage;
    }
    const slideIndex = numberFlag(flags, 'slide');
    const value =
      command === 'layout'
        ? (session as PptxDocument).layoutInspect({ ...(slideIndex ? { slideIndex } : {}) })
        : (session as PptxDocument).chartInspect({ ...(slideIndex ? { slideIndex } : {}) });
    print({ ok: true, value });
    return EXIT.ok;
  }

  if (command === 'template') {
    const action = rest[1];
    if (action !== 'inspect' && action !== 'fill') {
      process.stderr.write('template: inspect 또는 fill이 필요하다\n');
      return EXIT.usage;
    }
    let request: unknown;
    try {
      request = await parseRequest(flags, rest[2]);
    } catch (error) {
      process.stderr.write(`template: 요청 JSON을 읽을 수 없다: ${error instanceof Error ? error.message : String(error)}\n`);
      return EXIT.usage;
    }
    if (action === 'inspect') {
      const value = session.templateInspect(request as Record<string, never>);
      print({ ok: true, value });
      return EXIT.ok;
    }
    const result = session.templateFill(request as never) as
      | { ok: true; value: unknown; meta: { changedParts: string[]; revisionAfter: string } }
      | { ok: false; error: unknown };
    if (!result.ok) {
      print({ ok: false, error: result.error });
      return EXIT.failure;
    }
    const out = flags['out'];
    if (out) await writeFile(out, await session.export());
    print({ ok: true, value: result.value, changedParts: result.meta.changedParts, revision: result.meta.revisionAfter, ...(out ? { out } : {}) });
    return EXIT.ok;
  }

  if (command === 'batch') {
    let request: unknown;
    try {
      request = await parseRequest(flags, rest[1]);
    } catch (error) {
      process.stderr.write(`batch: 요청 JSON을 읽을 수 없다: ${error instanceof Error ? error.message : String(error)}\n`);
      return EXIT.usage;
    }
    const result = session.batchExecute(request as never) as
      | { ok: true; value: { committed: boolean; changedParts: string[]; skipped?: string[]; results: Array<{ ok: boolean }> }; meta: { revisionAfter: string } }
      | { ok: false; error: unknown };
    if (!result.ok) {
      print({ ok: false, error: result.error });
      return EXIT.failure;
    }
    const out = flags['out'];
    if (out && result.value.committed) await writeFile(out, await session.export());
    print({
      ok: result.value.committed,
      committed: result.value.committed,
      operations: result.value.results.length,
      failed: result.value.results.filter((entry) => !entry.ok).length,
      skipped: result.value.skipped ?? [],
      changedParts: result.value.changedParts,
      revision: result.meta.revisionAfter,
      ...(out && result.value.committed ? { out } : {}),
    });
    return result.value.committed ? EXIT.ok : EXIT.failure;
  }

  if (command === 'tx') {
    if (rest[1] !== 'run') {
      process.stderr.write('tx: run만 지원한다(트랜잭션 상태는 프로세스 안에서만 유지된다)\n');
      return EXIT.usage;
    }
    let plan: {
      abortOnFailure?: boolean;
      operations?: Array<{ operationId?: string; functionId: string; request?: unknown }>;
    };
    try {
      plan = (await parseRequest(flags, rest[2])) as typeof plan;
    } catch (error) {
      process.stderr.write(`tx: 요청 JSON을 읽을 수 없다: ${error instanceof Error ? error.message : String(error)}\n`);
      return EXIT.usage;
    }
    const operations = plan.operations ?? [];
    if (operations.length === 0) {
      process.stderr.write('tx: operations가 필요하다\n');
      return EXIT.usage;
    }
    const begin = await session.execute({ functionId: format === 'pptx' ? 'pptx.transaction.begin' : 'docx.transaction.begin', request: {} });
    if (!begin.ok) {
      print({ ok: false, error: begin.error });
      return EXIT.failure;
    }
    const transactionId = (begin.value as { transactionId: string }).transactionId;
    const applied: Array<{ operationId: string; ok: boolean; error?: unknown }> = [];
    for (const [index, operation] of operations.entries()) {
      const result = await session.execute({
        functionId: format === 'pptx' ? 'pptx.transaction.apply' : 'docx.transaction.apply',
        request: {
          transactionId,
          operationId: operation.operationId ?? `op-${index + 1}`,
          functionId: operation.functionId,
          request: operation.request ?? {},
        },
      });
      applied.push({
        operationId: operation.operationId ?? `op-${index + 1}`,
        ok: result.ok,
        ...(result.ok ? {} : { error: result.error }),
      });
      if (!result.ok && (plan.abortOnFailure ?? true)) break;
    }
    const failed = applied.filter((entry) => !entry.ok).length;
    if (failed > 0 && (plan.abortOnFailure ?? true)) {
      await session.execute({
        functionId: format === 'pptx' ? 'pptx.transaction.abort' : 'docx.transaction.abort',
        request: { transactionId },
      });
      print({ ok: false, committed: false, aborted: true, transactionId, applied });
      return EXIT.failure;
    }
    const commit = await session.execute({
      functionId: format === 'pptx' ? 'pptx.transaction.commit' : 'docx.transaction.commit',
      request: { transactionId },
    });
    if (!commit.ok) {
      print({ ok: false, error: commit.error });
      return EXIT.failure;
    }
    const out = flags['out'];
    if (out) await writeFile(out, await session.export());
    print({ ok: true, committed: true, transactionId, applied, commit: commit.value, ...(out ? { out } : {}) });
    return EXIT.ok;
  }

  // exec — 계약 함수 하나를 headless로 실행한다.
  const functionId = rest[1];
  if (functionId === undefined) {
    process.stderr.write('exec: functionId가 필요하다\n');
    return EXIT.usage;
  }
  let request: unknown;
  try {
    request = await parseRequest(flags, rest[2]);
  } catch (error) {
    process.stderr.write(`exec: 요청 JSON을 읽을 수 없다: ${error instanceof Error ? error.message : String(error)}\n`);
    return EXIT.usage;
  }
  const result = await invokeFunction(session, { functionId, request });
  if (!result.ok) {
    print({
      ok: false,
      error: result.error,
      meta: { changedParts: result.changedParts, requestDigest: result.requestDigest },
    });
    return EXIT.failure;
  }
  const out = flags['out'];
  if (out) await writeFile(out, await session.export());
  const document = summarizeDocument(session);
  print({
    ok: true,
    functionId,
    value: result.value,
    changedParts: result.changedParts,
    revision: result.revisionAfter,
    requestDigest: result.requestDigest,
    valueDigest: result.valueDigest,
    unsupported: result.unsupported,
    document: { objects: document.objects, parts: document.parts, inventoryDigest: document.inventoryDigest },
    ...(out ? { out } : {}),
  });
  return EXIT.ok;
}

const invokedDirectly = process.argv[1] !== undefined && import.meta.url === `file://${process.argv[1]}`;
if (invokedDirectly) {
  // `process.exit()`을 쓰지 않는다 — 큰 JSON 출력이 파이프 버퍼에 남은 채 잘린다(WO-0005A
  // `tools`/`manifest`가 250KB를 넘는다). 종료 코드만 설정하고 스트림 플러시를 기다린다.
  run(process.argv.slice(2))
    .then((code) => {
      process.exitCode = code;
    })
    .catch((error: unknown) => {
      process.stderr.write(`hd2lab-office: ${error instanceof Error ? error.stack ?? error.message : String(error)}\n`);
      process.exitCode = EXIT.internal;
    });
}
