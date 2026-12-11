#!/usr/bin/env node
/**
 * `hd2lab-office` — Office Engine 최소 CLI (WO-0001A A110 지원, WO-0005A에서 확장).
 *
 * 문서 연산 로직은 여기에 없다. 전부 `@pkpilot0026/pptx`의 계약 함수로 위임하고,
 * 이 파일은 파일 읽기/쓰기와 JSON 출력·종료 코드만 담당한다(Node 전용 표면).
 *
 *   hd2lab-office catalog
 *   hd2lab-office inspect <file.pptx>
 *   hd2lab-office slides <file.pptx> [--slide N]
 *   hd2lab-office find <file.pptx> <text> [--slide N] [--shape ID]
 *   hd2lab-office replace <file.pptx> <find> <replace> [--out FILE] [--slide N]
 *   hd2lab-office create <out.pptx> [--title T]
 */

import { readFile, writeFile } from 'node:fs/promises';

import { PPTX_CAPABILITY, PPTX_FUNCTIONS, PptxDocument } from '@pkpilot0026/pptx';
import { createPptx } from '@pkpilot0026/pptx/create';

export const EXIT = {
  ok: 0,
  usage: 64,
  failure: 65,
  internal: 70,
} as const;

const USAGE = `hd2lab-office — Office Standalone CLI

  catalog                              계약 함수 카탈로그(JSON)
  inspect <file.pptx>                  문서 인벤토리 요약(JSON)
  slides <file.pptx> [--slide N]       슬라이드·도형 조회(JSON)
  find <file.pptx> <text> [--slide N] [--shape ID]
  replace <file.pptx> <find> <replace> [--out FILE] [--slide N]
  create <out.pptx> [--title T]        새 프레젠테이션 생성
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

export async function run(argv: string[]): Promise<number> {
  const { positional, flags } = parseArgs(argv);
  const [command, ...rest] = positional;

  if (command === undefined || command === 'help' || flags['help'] === 'true') {
    process.stdout.write(USAGE);
    return command === undefined ? EXIT.usage : EXIT.ok;
  }

  if (command === 'catalog') {
    print({ contractCapability: PPTX_CAPABILITY, functions: PPTX_FUNCTIONS });
    return EXIT.ok;
  }

  if (command === 'create') {
    const out = rest[0];
    if (!out) {
      process.stderr.write('create: 출력 파일 경로가 필요하다\n');
      return EXIT.usage;
    }
    const bytes = await createPptx({
      ...(flags['title'] ? { title: flags['title'] } : {}),
      slides: [{ title: flags['title'] ?? 'Office Standalone', bullets: ['첫 번째 항목', '두 번째 항목'] }],
    });
    await writeFile(out, bytes);
    print({ ok: true, out, bytes: bytes.length });
    return EXIT.ok;
  }

  if (!['inspect', 'slides', 'find', 'replace'].includes(command)) {
    process.stderr.write(`알 수 없는 명령: ${command}\n${USAGE}`);
    return EXIT.usage;
  }

  const file = rest[0];
  if (!file) {
    process.stderr.write(`${command}: 입력 파일 경로가 필요하다\n`);
    return EXIT.usage;
  }

  const bytes = new Uint8Array(await readFile(file));
  let doc: PptxDocument;
  try {
    doc = PptxDocument.open(bytes);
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

  const slideIndex = numberFlag(flags, 'slide');

  if (command === 'inspect') {
    const inventory = doc.inspect();
    print({
      ok: true,
      format: inventory.format,
      documentId: inventory.identity.documentId,
      revision: inventory.revision.revision,
      bytes: inventory.identity.byteLength,
      parts: inventory.parts.length,
      slides: doc.slides().length,
      objects: {
        slides: inventory.objects.filter((entry) => entry.object.kind === 'slide').length,
        shapes: inventory.objects.filter((entry) => entry.object.kind === 'shape').length,
        tables: inventory.objects.filter((entry) => entry.object.kind === 'table').length,
        runs: inventory.objects.filter((entry) => entry.object.kind === 'run').length,
      },
      validation: { ok: inventory.validation.ok, errors: inventory.validation.errors },
      unsupported: inventory.unsupported.map((entry) => entry.feature),
    });
    return inventory.validation.ok ? EXIT.ok : EXIT.failure;
  }

  if (command === 'slides') {
    const result = doc.inspectSlides({ ...(slideIndex ? { slideIndex } : {}) });
    print(result.ok ? { ok: true, value: result.value } : { ok: false, error: result.error });
    return result.ok ? EXIT.ok : EXIT.failure;
  }

  if (command === 'find') {
    const text = rest[1];
    if (text === undefined) {
      process.stderr.write('find: 검색어가 필요하다\n');
      return EXIT.usage;
    }
    const result = doc.findText({
      text,
      ...(slideIndex ? { slideIndex } : {}),
      ...(flags['shape'] ? { shapeId: flags['shape'] } : {}),
    });
    print(result.ok ? { ok: true, value: result.value } : { ok: false, error: result.error });
    return result.ok ? EXIT.ok : EXIT.failure;
  }

  const find = rest[1];
  const replace = rest[2] ?? '';
  if (find === undefined) {
    process.stderr.write('replace: 찾을 문자열이 필요하다\n');
    return EXIT.usage;
  }
  const result = doc.replaceText({
    find,
    replace,
    ...(slideIndex ? { slideIndex } : {}),
  });
  if (!result.ok) {
    print({ ok: false, error: result.error });
    return EXIT.failure;
  }
  const out = flags['out'];
  if (out) await writeFile(out, await doc.export());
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

const invokedDirectly = process.argv[1] !== undefined && import.meta.url === `file://${process.argv[1]}`;
if (invokedDirectly) {
  run(process.argv.slice(2))
    .then((code) => process.exit(code))
    .catch((error: unknown) => {
      process.stderr.write(`hd2lab-office: ${error instanceof Error ? error.stack ?? error.message : String(error)}\n`);
      process.exit(EXIT.internal);
    });
}
