/**
 * 이 페이지가 에이전트에 주는 도구. 엔진 함수를 하나씩 내놓지 않고 네 개로 묶는다.
 *
 * 변경 도구는 하나뿐이다. 모델이 변경 전체를 순서대로 적어 보내면, 사용자는 그 목록을 한 번 보고
 * 한 번 승인하며, 문서에는 트랜잭션 하나로 들어간다(실행 취소도 한 번).
 */
import type { OfficeToolManifestEntry } from '@pkpilot0026/office-mcp-module/registry';
import { buildOfficeToolManifests } from '@pkpilot0026/office-mcp-module/registry';

import type { DocumentHostRef, HostDocument } from '../lib/document-host';
import { ReadError, readDocument } from './read';

export const SCREEN = 'screen';
const MAX_CHANGES = 200;

type Schema = Record<string, unknown>;

export interface PageTool {
  readonly name: string;
  readonly description: string;
  readonly inputSchema: { readonly type: 'object' } & Schema;
  readonly annotations: { readonly readOnlyHint: boolean; readonly destructiveHint?: boolean };
}

export interface ToolResult {
  readonly [key: string]: unknown;
  readonly isError?: boolean;
  readonly content: { readonly type: 'text'; readonly text: string }[];
}

/** 변경 목록에 넣을 수 있는 함수 — 삭제, 새 문서, 되돌리기, 묶음 실행은 뺀다. */
const CHANGES: ReadonlyMap<string, OfficeToolManifestEntry> = new Map(
  buildOfficeToolManifests()
    .filter((tool) => tool.kind === 'engine' && tool.effect === 'mutation' && tool.defaultPermission === 'ask')
    .filter((tool) => !/\.(batch|transaction|history)\./.test(tool.functionId!))
    .map((tool) => [tool.functionId!, tool]),
);

const requestSchema = (tool: OfficeToolManifestEntry): Schema =>
  ((tool.inputSchema as Schema)['properties'] as Record<string, Schema>)['input']!;

function signature(tool: OfficeToolManifestEntry): string {
  let schema = requestSchema(tool);
  const variants = (schema['oneOf'] ?? schema['anyOf']) as Schema[] | undefined;
  if (variants !== undefined && schema['properties'] === undefined) schema = variants[0]!;
  const required = (schema['required'] as string[] | undefined) ?? [];
  const optional = Object.keys((schema['properties'] as Schema | undefined) ?? {}).filter((key) => !required.includes(key));
  return `${tool.functionId} {${[...required, ...optional.map((key) => `${key}?`)].join(', ')}} ${tool.title.ko}`;
}

const DOCUMENT_ID = { type: 'string', description: `office_document_list가 알려준 ID. 화면의 문서는 "${SCREEN}".` };

export const TOOLS: readonly PageTool[] = [
  {
    name: 'office_document_list',
    description: '화면에 열린 문서와 사용자가 붙인 참고 파일의 목록. 가장 먼저 호출한다.',
    inputSchema: { type: 'object', additionalProperties: false, properties: {} },
    annotations: { readOnlyHint: true },
  },
  {
    name: 'office_document_read',
    description:
      '문서 내용을 위치 번호와 함께 읽는다. XLSX는 셀 주소, DOCX는 문단·표 셀·채울 칸({{이름}}), PPTX는 도형별 글자. 길면 next_cursor로 이어 읽거나 sheet·range·find로 좁힌다.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['documentId'],
      properties: {
        documentId: DOCUMENT_ID,
        sheet: { type: 'string', description: 'XLSX 시트 이름. 없으면 모든 시트.' },
        range: { type: 'string', description: 'XLSX 범위(예: A1:D20). sheet와 함께 쓴다.' },
        find: { type: 'string', description: '이 글자가 있는 줄만 돌려준다.' },
        cursor: { type: 'string', description: '앞 결과의 next_cursor.' },
      },
    },
    annotations: { readOnlyHint: true },
  },
  {
    name: 'office_function_describe',
    description: '변경 함수의 자세한 입력 형식. 아래 목록만으로 입력을 알 수 없을 때 쓴다.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['functionIds'],
      properties: { functionIds: { type: 'array', minItems: 1, maxItems: 6, items: { type: 'string' } } },
    },
    annotations: { readOnlyHint: true },
  },
  {
    name: 'office_document_applyChanges',
    description: [
      '화면의 문서를 바꾼다. 필요한 변경을 모두 changes에 순서대로 담아 한 번만 호출한다. 사용자가 목록을 보고 승인한다.',
      '하나라도 실패하면 아무것도 바뀌지 않는다. 행을 넣으면 뒤 변경의 행 번호도 그만큼 밀린다.',
      '표에 행이 모자라면 같은 목록의 앞에서 필요한 만큼만 넣는다. 양식에 이미 있는 빈 행부터 채운다.',
      '함수(이름 {입력, 선택?} 뜻):',
      ...[...CHANGES.values()].map(signature),
    ].join('\n'),
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['documentId', 'expectedRevision', 'changes'],
      properties: {
        documentId: { type: 'string', enum: [SCREEN] },
        expectedRevision: { type: 'string', description: '마지막으로 읽은 결과의 revision.' },
        changes: {
          type: 'array',
          minItems: 1,
          maxItems: MAX_CHANGES,
          items: {
            type: 'object',
            additionalProperties: false,
            required: ['functionId', 'request'],
            properties: { functionId: { type: 'string', enum: [...CHANGES.keys()] }, request: { type: 'object' } },
          },
        },
      },
    },
    annotations: { readOnlyHint: false, destructiveHint: true },
  },
];

const text = (body: string): ToolResult => ({ content: [{ type: 'text', text: body }] });
const fail = (code: string, message: string, extra: Record<string, unknown> = {}): ToolResult => ({
  isError: true,
  content: [{ type: 'text', text: JSON.stringify({ status: 'error', code, message, ...extra }) }],
});

export interface References {
  /** `ref1`, `ref2` … → 문서. 읽기만 한다. */
  readonly documents: ReadonlyMap<string, HostDocument>;
}

export async function callTool(
  name: string,
  args: Record<string, unknown>,
  host: DocumentHostRef,
  references: References,
): Promise<ToolResult> {
  const active = async (): Promise<HostDocument | null> => (await host.current?.active()) ?? null;

  if (name === 'office_document_list') {
    const screen = await active();
    const describe = (documentId: string, doc: HostDocument) => ({
      documentId, fileName: doc.fileName, format: doc.kind, editable: documentId === SCREEN, revision: doc.revision(),
    });
    return text(JSON.stringify({
      documents: [
        ...(screen === null ? [] : [describe(SCREEN, screen)]),
        ...[...references.documents].map(([id, doc]) => describe(id, doc)),
      ],
      ...(screen === null ? { note: '화면에 열린 문서가 없습니다. 사용자에게 문서를 열어 달라고 하세요.' } : {}),
    }));
  }

  if (name === 'office_document_read') {
    const id = String(args['documentId']);
    const doc = id === SCREEN ? await active() : (references.documents.get(id) ?? null);
    if (doc === null) return fail('DOCUMENT_NOT_FOUND', `문서 "${id}"가 없습니다. office_document_list로 확인하세요.`);
    try {
      const page = await readDocument(doc, args);
      return text([
        `${doc.fileName} (${doc.kind})`,
        `revision: ${doc.revision()}`,
        ...(page.nextCursor === null ? [] : [`has_more: true, next_cursor: ${page.nextCursor}`]),
        '',
        page.text,
      ].join('\n'));
    } catch (cause) {
      if (cause instanceof ReadError) return fail('READ_FAILED', cause.message);
      throw cause;
    }
  }

  if (name === 'office_function_describe') {
    const ids = Array.isArray(args['functionIds']) ? args['functionIds'].map(String) : [];
    const unknown = ids.filter((id) => !CHANGES.has(id));
    if (ids.length === 0 || unknown.length > 0) return fail('FUNCTION_NOT_FOUND', `쓸 수 없는 함수: ${unknown.join(', ')}`);
    return text(JSON.stringify(ids.map((id) => ({ functionId: id, title: CHANGES.get(id)!.title.ko, request: requestSchema(CHANGES.get(id)!) }))));
  }

  if (name === 'office_document_applyChanges') {
    if (args['documentId'] !== SCREEN) return fail('READ_ONLY', '참고 파일은 바꿀 수 없습니다. 화면의 문서만 바꿉니다.');
    const doc = await active();
    if (doc === null || host.current === null) return fail('DOCUMENT_NOT_FOUND', '화면에 열린 문서가 없습니다.');
    const changes = args['changes'];
    if (!Array.isArray(changes) || changes.length === 0 || changes.length > MAX_CHANGES) {
      return fail('INVALID_REQUEST', `changes는 1~${MAX_CHANGES}개의 목록이어야 합니다.`);
    }
    const ops = [];
    for (const [index, change] of (changes as { functionId?: unknown; request?: unknown }[]).entries()) {
      const functionId = String(change?.functionId);
      const tool = CHANGES.get(functionId);
      if (tool === undefined) return fail('PERMISSION_DENIED', `쓸 수 없는 함수입니다: ${functionId}`, { change: index });
      if (tool.format !== doc.kind) return fail('INVALID_REQUEST', `${doc.kind} 문서에 ${functionId}를 쓸 수 없습니다.`, { change: index });
      ops.push({ functionId, request: change.request, label: '에이전트 편집' });
    }
    const outcome = await host.current.apply(ops, String(args['expectedRevision']));
    if (!outcome.ok) {
      return fail(outcome.error?.code ?? 'INTERNAL', outcome.error?.message ?? '적용하지 못했습니다.', {
        documentUnchanged: true,
        ...(outcome.results.length > 0 ? { change: outcome.results.length - 1 } : {}),
      });
    }
    return text(JSON.stringify({ status: 'ok', applied: ops.length, revision: outcome.revisionAfter, saved: false }));
  }
  return fail('TOOL_NOT_FOUND', name);
}
