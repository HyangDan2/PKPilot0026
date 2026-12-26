/**
 * 이 페이지가 에이전트에 주는 도구. 엔진 함수를 하나씩 내놓지 않고 네 개로 묶는다.
 *
 * 변경 도구는 하나뿐이다. 모델이 변경 전체를 순서대로 적어 보내면, 사용자는 그 목록을 한 번 보고
 * 한 번 승인하며, 문서에는 트랜잭션 하나로 들어간다(실행 취소도 한 번).
 */
import type { OfficeToolManifestEntry } from '@pkpilot0026/office-mcp-module/registry';
import { buildOfficeToolManifests } from '@pkpilot0026/office-mcp-module/registry';

import type { DocumentHostRef, HostDocument } from '../lib/document-host';
import {
  ActuatorError,
  OFFICE_MEDIA_COPY,
  OFFICE_MEDIA_COPY_SCHEMA,
  PPTX_TABLE_FILL_ROWS,
  PPTX_TABLE_FILL_ROWS_SCHEMA,
  XLSX_RANGE_FILL,
  XLSX_RANGE_FILL_SCHEMA,
  expandOfficeMediaCopy,
  expandPptxTableFillRows,
  expandXlsxRangeFill,
  normalizePptxTemplateFill,
} from './actuators';
import { FILL_ROWS, FILL_ROWS_SCHEMA, FillRowsError, expandFillRows } from './fill-rows';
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

const SYNTHETIC_ACTUATORS: ReadonlyMap<string, { readonly title: string; readonly schema: Schema }> = new Map([
  [FILL_ROWS, { title: '표의 여러 행 채우기', schema: FILL_ROWS_SCHEMA as Schema }],
  [XLSX_RANGE_FILL, { title: '시트 2D 범위 채우기(수식 재계산 포함)', schema: XLSX_RANGE_FILL_SCHEMA as Schema }],
  [PPTX_TABLE_FILL_ROWS, { title: 'PPTX 표 여러 행 채우기', schema: PPTX_TABLE_FILL_ROWS_SCHEMA as Schema }],
  [OFFICE_MEDIA_COPY, { title: '참고 파일 이미지를 화면 문서 그림으로 복사', schema: OFFICE_MEDIA_COPY_SCHEMA as Schema }],
]);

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
        mode: { type: 'string', enum: ['content', 'summary'], description: 'summary는 구조·행열 수·열 합계/평균/최소/최대·합계행·이미지 메타만 요약.' },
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
      `DOCX 표에 여러 행을 채울 때는 ${FILL_ROWS} 하나로 쓴다. 빈 행부터 채우고 모자란 행은 넣어 준다. 글자가 있는 행은 아래로 민다. insertRow의 at은 그 행 뒤에 넣는다는 뜻이다.`,
      `예: {"functionId":"${FILL_ROWS}","request":{"table":0,"row":1,"rows":[["가","1"],["나","2"]]}}`,
      '함수(이름 {입력, 선택?} 뜻):',
      `${FILL_ROWS} {table, row, rows} 표의 row행부터 여러 행 채우기`,
      `${XLSX_RANGE_FILL} {sheet, startCell, values} 시트 2D 범위 채우기(=수식 자동 재계산)`,
      `${PPTX_TABLE_FILL_ROWS} {ref?, startRow?, rows} PPTX 표 여러 행 채우기`,
      `${OFFICE_MEDIA_COPY} {sourceDocumentId, sourcePartName, targetRef?, targetPartName?} 참고 파일 이미지 복사`,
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
            properties: {
              functionId: { type: 'string', enum: [...SYNTHETIC_ACTUATORS.keys(), ...CHANGES.keys()] },
              request: { type: 'object' },
            },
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

export interface EmptyValueWarning {
  readonly change: number;
  readonly functionId: string;
  readonly field: string;
}

/** 승인 경고용 — 변경 목록 안의 빈 문자열·빈 셀 값을 찾는다. */
export function detectEmptyValues(changes: readonly { functionId?: unknown; request?: unknown }[]): EmptyValueWarning[] {
  const warnings: EmptyValueWarning[] = [];
  changes.forEach((change, index) => {
    const functionId = String(change?.functionId ?? '');
    const req = (change?.request ?? {}) as Record<string, unknown>;
    if ((functionId === 'docx.template.fill' || functionId === 'pptx.template.fill') && req['values'] !== null && typeof req['values'] === 'object') {
      for (const [key, val] of Object.entries(req['values'] as Record<string, unknown>)) {
        if (typeof val === 'string' && val.trim() === '') warnings.push({ change: index, functionId, field: `values.${key}` });
      }
    } else if ((functionId === 'docx.table.setCellText' || functionId === 'pptx.table.setCellText') && typeof req['text'] === 'string' && req['text'].trim() === '') {
      warnings.push({ change: index, functionId, field: 'text' });
    } else if ((functionId === FILL_ROWS || functionId === PPTX_TABLE_FILL_ROWS) && Array.isArray(req['rows'])) {
      (req['rows'] as unknown[]).forEach((row, r) => {
        if (!Array.isArray(row)) return;
        row.forEach((cell, c) => {
          if (typeof cell === 'string' && cell.trim() === '') warnings.push({ change: index, functionId, field: `rows[${r}][${c}]` });
        });
      });
    } else if (functionId === XLSX_RANGE_FILL && Array.isArray(req['values'])) {
      (req['values'] as unknown[]).forEach((row, r) => {
        if (!Array.isArray(row)) return;
        row.forEach((cell, c) => {
          if (cell === null || (typeof cell === 'string' && cell.trim() === '')) {
            warnings.push({ change: index, functionId, field: `values[${r}][${c}]` });
          }
        });
      });
    } else if ((functionId === 'pptx.text.replace' || functionId === 'pptx.shape.setText') && typeof req['text'] === 'string' && req['text'].trim() === '') {
      warnings.push({ change: index, functionId, field: 'text' });
    } else if (functionId === 'xlsx.cell.set' && req['value'] !== null && typeof req['value'] === 'object') {
      const value = req['value'] as { kind?: unknown; value?: unknown };
      if (value.kind === 'empty' || (value.kind === 'string' && typeof value.value === 'string' && value.value.trim() === '')) {
        warnings.push({ change: index, functionId, field: 'value' });
      }
    }
  });
  return warnings;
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
    const unknown = ids.filter((id) => !SYNTHETIC_ACTUATORS.has(id) && !CHANGES.has(id));
    if (ids.length === 0 || unknown.length > 0) return fail('FUNCTION_NOT_FOUND', `쓸 수 없는 함수: ${unknown.join(', ')}`);
    return text(JSON.stringify(ids.map((id) => {
      const synthetic = SYNTHETIC_ACTUATORS.get(id);
      if (synthetic !== undefined) return { functionId: id, title: synthetic.title, request: synthetic.schema };
      const tool = CHANGES.get(id)!;
      let reqSchema = requestSchema(tool);
      if (id === 'pptx.template.fill' && reqSchema['properties'] !== undefined) {
        reqSchema = {
          ...reqSchema,
          properties: {
            ...(reqSchema['properties'] as Schema),
            slideNumber: { type: 'integer', minimum: 1, description: 'slideIndex 별칭(1부터).' },
          },
        };
      }
      return { functionId: id, title: tool.title.ko, request: reqSchema };
    })));
  }

  if (name === 'office_document_applyChanges') {
    if (args['documentId'] !== SCREEN) return fail('READ_ONLY', '참고 파일은 바꿀 수 없습니다. 화면의 문서만 바꿉니다.');
    const doc = await active();
    if (doc === null || host.current === null) return fail('DOCUMENT_NOT_FOUND', '화면에 열린 문서가 없습니다.');
    // 목록을 JSON 글자로 보내는 모델이 있다. 온전한 JSON이면 풀고, 깨진 것은 고치지 않고 돌려보낸다.
    let changes = args['changes'];
    if (typeof changes === 'string') {
      try {
        changes = JSON.parse(changes) as unknown;
      } catch {
        return fail('INVALID_REQUEST', 'changes가 온전한 JSON 목록이 아닙니다. 따옴표로 감싸지 말고 목록 그대로 보내세요.', { documentUnchanged: true });
      }
    }
    if (!Array.isArray(changes) || changes.length === 0 || changes.length > MAX_CHANGES) {
      return fail('INVALID_REQUEST', `changes는 1~${MAX_CHANGES}개의 목록이어야 합니다.`);
    }
    const ops = [];
    const from: number[] = []; // 엔진 변경 → 모델이 적은 목록의 번호
    let resized = false;
    for (const [index, change] of (changes as { functionId?: unknown; request?: unknown }[]).entries()) {
      const functionId = String(change?.functionId);
      if (functionId === FILL_ROWS) {
        if (doc.kind !== 'docx') return fail('INVALID_REQUEST', `${doc.kind} 문서에 ${functionId}를 쓸 수 없습니다.`, { change: index, documentUnchanged: true });
        // 펼칠 때 지금 문서의 행 번호를 본다. 앞 변경이 표 모양을 바꾸면 그 번호가 틀려진다.
        if (resized) return fail('INVALID_REQUEST', `${FILL_ROWS}는 행·열을 바꾸는 다른 변경보다 앞에 한 번만 씁니다.`, { change: index, documentUnchanged: true });
        try {
          for (const op of await expandFillRows(doc, change.request)) {
            ops.push({ ...op, label: '에이전트 편집' });
            from.push(index);
          }
        } catch (cause) {
          if (cause instanceof FillRowsError) return fail('INVALID_REQUEST', cause.message, { change: index, documentUnchanged: true });
          throw cause;
        }
        resized = true;
        continue;
      }
      if (functionId === XLSX_RANGE_FILL) {
        if (doc.kind !== 'xlsx') return fail('INVALID_REQUEST', `${doc.kind} 문서에 ${functionId}를 쓸 수 없습니다.`, { change: index, documentUnchanged: true });
        try {
          for (const op of expandXlsxRangeFill(change.request)) {
            ops.push({ ...op, label: '에이전트 편집' });
            from.push(index);
          }
        } catch (cause) {
          if (cause instanceof ActuatorError) return fail(cause.code, cause.message, { change: index, documentUnchanged: true });
          throw cause;
        }
        continue;
      }
      if (functionId === PPTX_TABLE_FILL_ROWS) {
        if (doc.kind !== 'pptx') return fail('INVALID_REQUEST', `${doc.kind} 문서에 ${functionId}를 쓸 수 없습니다.`, { change: index, documentUnchanged: true });
        try {
          for (const op of await expandPptxTableFillRows(doc, change.request)) {
            ops.push({ ...op, label: '에이전트 편집' });
            from.push(index);
          }
        } catch (cause) {
          if (cause instanceof ActuatorError) return fail(cause.code, cause.message, { change: index, documentUnchanged: true });
          throw cause;
        }
        continue;
      }
      if (functionId === OFFICE_MEDIA_COPY) {
        try {
          const resolveSource = (id: string): HostDocument | null => (id === SCREEN ? doc : (references.documents.get(id) ?? null));
          for (const op of await expandOfficeMediaCopy(doc, change.request, resolveSource)) {
            ops.push({ ...op, label: '에이전트 편집' });
            from.push(index);
          }
        } catch (cause) {
          if (cause instanceof ActuatorError) return fail(cause.code, cause.message, { change: index, documentUnchanged: true });
          throw cause;
        }
        continue;
      }
      const tool = CHANGES.get(functionId);
      if (tool === undefined) return fail('PERMISSION_DENIED', `쓸 수 없는 함수입니다: ${functionId}`, { change: index });
      if (tool.format !== doc.kind) return fail('INVALID_REQUEST', `${doc.kind} 문서에 ${functionId}를 쓸 수 없습니다.`, { change: index });
      if (/^docx\.table\.insert/.test(functionId)) resized = true;
      let normalizedRequest = change.request;
      if (functionId === 'pptx.template.fill' || functionId === 'docx.template.fill') {
        try {
          normalizedRequest = normalizePptxTemplateFill(change.request);
        } catch (cause) {
          if (cause instanceof ActuatorError) return fail(cause.code, cause.message, { change: index, documentUnchanged: true });
          throw cause;
        }
      }
      ops.push({ functionId, request: normalizedRequest, label: '에이전트 편집' });
      from.push(index);
    }
    if (ops.length === 0) return fail('INVALID_REQUEST', '바꿀 내용이 없습니다.');
    const outcome = await host.current.apply(ops, String(args['expectedRevision']));
    if (!outcome.ok) {
      const failed = outcome.results.length - 1;
      const noCell = ops[failed]?.functionId === 'docx.table.setCellText' && outcome.error?.code === 'TARGET_NOT_FOUND';
      return fail(outcome.error?.code ?? 'INTERNAL', outcome.error?.message ?? '적용하지 못했습니다.', {
        ...(noCell ? { hint: `표에 그 행이 없습니다. ${FILL_ROWS}를 쓰면 모자란 행을 넣고 채웁니다.` } : {}),
        documentUnchanged: true,
        ...(outcome.results.length > 0 ? { change: from[failed] } : {}),
      });
    }
    const emptyWarnings = detectEmptyValues(changes as { functionId?: unknown; request?: unknown }[]);
    return text(JSON.stringify({
      status: 'ok',
      applied: changes.length,
      revision: outcome.revisionAfter,
      saved: false,
      ...(emptyWarnings.length > 0 ? { warnings: emptyWarnings } : {}),
    }));
  }
  return fail('TOOL_NOT_FOUND', name);
}
