/**
 * R2.0 Office MCP — 도구 전수 인벤토리 · capability matrix 생성기.
 *
 * 실행: `npx tsx docs/engineering-a/wo-r20-a/tools/build-tool-inventory.ts`
 * 출력(결정론적, 타임스탬프 없음):
 *   - docs/engineering-a/wo-r20-a/TOOL_INVENTORY.json
 *   - docs/engineering-a/wo-r20-a/TOOL_INVENTORY.md
 *   - docs/engineering-a/wo-r20-a/CAPABILITY_MATRIX_MCP.md
 *
 * 원천은 항상 모듈 레지스트리(`buildOfficeToolManifests`) 하나다 — 손으로 쓴 도구 표가 없다.
 */

import { mkdir, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { CONTRACT_VERSION } from '@pkpilot0026/contracts';
import {
  OFFICE_MCP_MODULE_VERSION,
  OFFICE_MCP_TOOL_MANIFEST_VERSION,
  buildOfficeToolManifests,
  officeToolListJson,
  type OfficeToolManifestEntry,
} from '@pkpilot0026/office-mcp-module';

const here = fileURLToPath(new URL('.', import.meta.url));
const outDir = resolve(here, '..');

const list = officeToolListJson();
const tools = list.tools;

function countBy<T extends string>(values: readonly T[]): Record<string, number> {
  const out: Record<string, number> = {};
  for (const value of values) out[value] = (out[value] ?? 0) + 1;
  return Object.fromEntries(Object.entries(out).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)));
}

const formats = ['pptx', 'docx', 'xlsx'] as const;

const byFormat = Object.fromEntries(
  formats.map((format) => {
    const subset = tools.filter((tool) => tool.kind === 'engine' && tool.format === format);
    return [
      format,
      {
        total: subset.length,
        byEffect: countBy(subset.map((tool) => tool.effect)),
        byPermission: countBy(subset.map((tool) => tool.defaultPermission)),
        readOnly: subset.filter((tool) => tool.readOnly).length,
        destructive: subset.filter((tool) => tool.destructive).length,
        creates: subset.filter((tool) => tool.creates).length,
      },
    ];
  }),
) as Record<string, unknown>;

const lifecycleTools = tools.filter((tool) => tool.kind === 'lifecycle');

const inventory = {
  schemaVersion: '1.0',
  source: 'registry.ts#buildOfficeToolManifests (format manifests v' + CONTRACT_VERSION + ')',
  contractVersion: CONTRACT_VERSION,
  moduleId: 'office',
  moduleVersion: OFFICE_MCP_MODULE_VERSION,
  toolManifestVersion: OFFICE_MCP_TOOL_MANIFEST_VERSION,
  naming: {
    policy: 'MCPilot0001 @mcpilot/contracts TOOL_NAME_PATTERN ^[a-zA-Z0-9_-]{1,64}$',
    rule: "toolName = functionId.replaceAll('.', '_')",
    bijective: true,
    originalFunctionId: 'kept in description, tool manifest functionId, and result meta.functionId',
  },
  counts: {
    total: list.count,
    engine: list.engineCount,
    lifecycle: list.lifecycleCount,
    byEffect: countBy(tools.map((tool) => tool.effect)),
    byPermission: countBy(tools.map((tool) => tool.defaultPermission)),
  },
  toolListDigest: list.digest,
  byFormat,
  tools: tools.map((tool: OfficeToolManifestEntry) => ({
    name: tool.name,
    functionId: tool.functionId,
    kind: tool.kind,
    format: tool.format,
    title: tool.title,
    effect: tool.effect,
    defaultPermission: tool.defaultPermission,
    destructive: tool.destructive,
    readOnly: tool.readOnly,
    idempotent: tool.idempotent,
    creates: tool.creates,
    preservation: tool.preservation,
    functionVersion: tool.functionVersion,
    toolManifestVersion: tool.toolManifestVersion,
    sourceSchemaId: tool.sourceSchemaId,
    inputSchemaDigest: tool.inputSchemaDigest,
    outputSchemaDigest: tool.outputSchemaDigest,
    requiresDocument: tool.requiresDocument,
    errorCodes: [...tool.errorCodes],
    description: tool.description,
  })),
};

function mdTable(headers: string[], rows: string[][]): string {
  const escape = (cell: string) => cell.replaceAll('|', '\\|');
  return [
    `| ${headers.join(' | ')} |`,
    `| ${headers.map(() => '---').join(' | ')} |`,
    ...rows.map((row) => `| ${row.map(escape).join(' | ')} |`),
  ].join('\n');
}

const summaryTable = mdTable(
  ['구분', '도구 수', 'read', 'validate', 'mutation', 'create', 'delete', 'session'],
  [
    ...formats.map((format) => {
      const subset = tools.filter((tool) => tool.kind === 'engine' && tool.format === format);
      const effects = countBy(subset.map((tool) => tool.effect));
      return [
        format.toUpperCase(),
        String(subset.length),
        String(effects.read ?? 0),
        String(effects.validate ?? 0),
        String(effects.mutation ?? 0),
        String(effects.create ?? 0),
        String(effects.delete ?? 0),
        String(effects.session ?? 0),
      ];
    }),
    (() => {
      const effects = countBy(lifecycleTools.map((tool) => tool.effect));
      return [
        'lifecycle (모듈 도구)',
        String(lifecycleTools.length),
        String(effects.read ?? 0),
        String(effects.validate ?? 0),
        String(effects.mutation ?? 0),
        String(effects.create ?? 0),
        String(effects.delete ?? 0),
        String(effects.session ?? 0),
      ];
    })(),
    [
      '**합계**',
      `**${tools.length}**`,
      `**${tools.filter((tool) => tool.effect === 'read').length}**`,
      `**${tools.filter((tool) => tool.effect === 'validate').length}**`,
      `**${tools.filter((tool) => tool.effect === 'mutation').length}**`,
      `**${tools.filter((tool) => tool.effect === 'create').length}**`,
      `**${tools.filter((tool) => tool.effect === 'delete').length}**`,
      `**${tools.filter((tool) => tool.effect === 'session').length}**`,
    ],
  ],
);

const lifecycleTable = mdTable(
  ['도구 이름', '효과', '기본 권한', '문서 필요', '설명'],
  lifecycleTools.map((tool) => [
    `\`${tool.name}\``,
    tool.effect,
    tool.defaultPermission,
    tool.requiresDocument ? '예' : '아니오',
    tool.title.ko,
  ]),
);

const inventoryLines: string[] = [
  '# R2.0 Office MCP 도구 전수 인벤토리',
  '',
  `- 계약: **Contract v${CONTRACT_VERSION}** (118함수 = PPTX 51 · DOCX 42 · XLSX 25) + 모듈 생명주기 6도구 = **${tools.length}도구**`,
  `- 모듈: \`office@${OFFICE_MCP_MODULE_VERSION}\` · 도구 manifest v${OFFICE_MCP_TOOL_MANIFEST_VERSION}`,
  `- 도구 목록 다이제스트(\`officeToolListJson().digest\`): \`${list.digest}\``,
  '- 생성기: `docs/engineering-a/wo-r20-a/tools/build-tool-inventory.ts` (원천: `packages/office-mcp-module/src/registry.ts`)',
  '- 단일 정본: 도구 이름·결과 스키마·오류 코드·버전·효과 분류·기본 권한 전부 `registry.ts` + `policy.ts` + `errors.ts`에서만 나온다.',
  '',
  '## 요약',
  '',
  summaryTable,
  '',
  '효과 → 기본 권한: `read`/`validate`/`session` → `allow`, `mutation`/`create` → `ask`(host 승인 훅), `delete` → `deny`.',
  '`external-send`·미등록 capability는 도구로 노출하지 않으며 항상 `deny`다.',
  '',
  '## 도구 이름 규칙',
  '',
  '- frozen `MCPilot0001`의 `TOOL_NAME_PATTERN`은 `^[a-zA-Z0-9_-]{1,64}$`로 점(`.`)을 허용하지 않는다.',
  '- 따라서 **기계적 단일 투영** `toolName = functionId.replaceAll(\'.\', \'_\')`만 적용한다(예: `pptx.text.set` → `pptx_text_set`).',
  '  118함수 모두 1:1 유일 투영이며 별칭·중복 도구는 없다. 원본 `functionId`는 도구 설명·`functionId` 필드·결과 `meta.functionId`에 그대로 남는다.',
  '- 엔진 도구 입력은 봉투 `{ documentId, input, expectedRevision?, includeDocument? }`이고 `input` 서브스키마는 manifest 입력 스키마 **그 객체 그대로**다.',
  '  `outputSchema`는 manifest 출력 스키마와 깊은 동등이며, 성공 `structuredContent`는 그 스키마를 통과한다(실패는 `isError:true` + 구조화 JSON content).',
  '',
  '## 생명주기 도구 6개',
  '',
  lifecycleTable,
  '',
  '## 형식별 전수 목록',
  '',
];

for (const format of formats) {
  const subset = tools.filter((tool) => tool.kind === 'engine' && tool.format === format);
  inventoryLines.push(`### ${format.toUpperCase()} (${subset.length}함수)`);
  inventoryLines.push('');
  inventoryLines.push(
    mdTable(
      ['functionId', '도구 이름', '효과', '권한', '보존 등급', 'creates', 'idempotent', '입력 스키마 id', 'input digest(앞 12)', 'output digest(앞 12)'],
      subset.map((tool) => [
        `\`${tool.functionId}\``,
        `\`${tool.name}\``,
        tool.effect,
        tool.defaultPermission,
        tool.preservation ?? '-',
        tool.creates ? 'true' : 'false',
        tool.idempotent === null ? 'null' : String(tool.idempotent),
        `\`${tool.sourceSchemaId ?? '-'}\``,
        tool.inputSchemaDigest.slice(0, 12),
        tool.outputSchemaDigest.slice(0, 12),
      ]),
    ),
  );
  inventoryLines.push('');
}

inventoryLines.push(
  '## 조회 / 생성 / 편집 / 검증 / 저장 / 미지원 매핑',
  '',
  '- **조회(read, allow)**: `inspect`·`inventory`·`list`·`read`·`find`·`check`·`refresh`·`state`·`status` 동사 함수 + `office_document_open`·`office_document_list`.',
  '- **검증(validate, allow)**: `office_document_validate`(+ 각 inspect/`ref.check`).',
  '- **생성(create, ask)**: `pptx.presentation.create`·`docx.document.create`(새 문서 바이트 반환) · `office_document_create`(workspace 파일 생성 + 세션 바인딩).',
  '- **편집(mutation, ask)**: 위를 제외한 모든 상태 변경 함수 + `office_document_save`.',
  '- **저장**: `office_document_save`(expectedRevision 필수, 디스크 원본 digest 일치 시에만 원자적 temp+rename 저장, no-op 바이트 보존).',
  '- **삭제(delete, deny)**: `delete`·`deleteRow`·`deleteColumn`·`remove`·`clear` 동사 11함수. 기본 `deny`이며 host가 명시적으로 권한을 재정의할 때만 승인 경로로 실행된다.',
  '  `*.batch.execute`·`*.transaction.apply`의 하위 `functionId`도 같은 정책으로 검사해 상위 도구로 삭제 `deny`를 우회할 수 없다.',
  '- **미지원**: 118함수 모두 엔진에 구현되어 있다(미구현·가짜 도구 0). 엔진 수준 미지원 기능 목록은 [`docs/release/CAPABILITY_MATRIX.md`](../../../release/CAPABILITY_MATRIX.md)를 그대로 따르며,',
  '  실행 결과의 `value`·`meta.unsupported`와 `office_document_validate.unsupported`로 보고된다.',
  '  외부 전송(`external-send`)·미등록 capability(`unregistered`)는 엔진 함수가 없고 정책상 항상 `deny`다.',
  '',
);

const capabilityMatrix = `# R2.0 Office MCP — Capability Matrix (Pickle A 제출)

- 기준: PKPilot0026 Contract **v${CONTRACT_VERSION}** · base \`0dcfe41b7988d103f5c2c659e2641f512c54e936\` (R1.3 Closure)
- 모듈: \`@pkpilot0026/office-mcp-module\` \`office@${OFFICE_MCP_MODULE_VERSION}\` · 도구 manifest v${OFFICE_MCP_TOOL_MANIFEST_VERSION} · **${tools.length}도구** (엔진 ${list.engineCount} + 생명주기 ${list.lifecycleCount})
- 도구 목록 다이제스트: \`${list.digest}\`

## 1. 형식 · 기능 매트릭스

${summaryTable}

| 능력 | XLSX | PPTX | DOCX | 근거 |
| --- | --- | --- | --- | --- |
| 열기(OPC 검증) | ✔ | ✔ | ✔ | \`office_document_open\` → \`XlsxDocument\`·\`PptxDocument\`·\`DocxDocument\` |
| 새 문서 생성 | ✔ | ✔ | ✔ | \`office_document_create\` → 기존 \`createWorkbook+writeXlsxBrowser\`·\`createPptx\`·\`createDocx\` |
| 읽기 / 조회 | ✔ | ✔ | ✔ | read 효과 ${tools.filter((tool) => tool.effect === 'read' && tool.kind === 'engine').length}함수 |
| 부분 수정 | ✔ | ✔ | ✔ | mutation 효과 ${tools.filter((tool) => tool.effect === 'mutation' && tool.kind === 'engine').length}함수 |
| 구조 검증 | ✔ | ✔ | ✔ | \`office_document_validate\`(\`session.inspect().validation\`) |
| 저장 / 재개방 | ✔ | ✔ | ✔ | \`office_document_save\`(원자적 temp+rename) → \`office_document_open\` |
| 비대상 파트 보존 | ✔ | ✔ | ✔ | \`meta.changedParts\` + E2E 파트 해시 비교(\`evidence/mcp-e2e-evidence.json\`) |
| 삭제(기본 deny) | ✔ | ✔ | ✔ | delete 효과 ${tools.filter((tool) => tool.effect === 'delete').length}함수 — host 재정의 없이는 거부 |

## 2. 권한 정책 매트릭스

| 효과 | 기본 권한 | 실행 조건 | 해당 도구 수 |
| --- | --- | --- | --- |
| \`read\` | \`allow\` | 승인 없이 실행 | ${tools.filter((tool) => tool.effect === 'read').length} |
| \`validate\` | \`allow\` | 승인 없이 실행 | ${tools.filter((tool) => tool.effect === 'validate').length} |
| \`session\` | \`allow\` | 승인 없이 실행(\`office_document_close\`) | ${tools.filter((tool) => tool.effect === 'session').length} |
| \`mutation\` | \`ask\` | host 승인 훅 \`true\` + \`expectedRevision\` 필수 | ${tools.filter((tool) => tool.effect === 'mutation').length} |
| \`create\` | \`ask\` | host 승인 훅 \`true\` | ${tools.filter((tool) => tool.effect === 'create').length} |
| \`delete\` | \`deny\` | host가 \`permissions\`로 명시 재정의한 경우에만 ask/allow | ${tools.filter((tool) => tool.effect === 'delete').length} |
| \`external-send\` / 미등록 | \`deny\` | 노출 없음(항상 거부) | 0 |

- 배치·트랜잭션 하위 명령(\`operations[].functionId\`, \`transaction.apply.functionId\`)도 같은 표로 검사한다. 삭제·미등록 하위 명령이 하나라도 있으면 상위 도구 전체가 \`PERMISSION_DENIED\`다.
- MCP 도구 인자로 권한을 바꿀 수 없다. 권한 재정의는 모듈 생성 시 host 코드가 소유한다(미등록 도구 키·잘못된 값은 생성 시 throw).

## 3. Transport · 호환 매트릭스

| 항목 | 상태 | 근거 |
| --- | --- | --- |
| 로컬 \`stdio\` | **TESTED PASS** | 공식 \`@modelcontextprotocol/sdk@1.32.2\` \`StdioClientTransport\` + frozen MCPilot0001 Runtime/stdio transport, E2E 50/50 |
| Streamable HTTP | **TESTED PASS (loopback + Bearer)** | frozen MCPilot0001 \`startHttpServer\` \`/mcp\`, 무인증 401·두 세션 \`SESSION_MISMATCH\` 확인 |
| 공개 무인증 HTTP | **DENIED (지원 안 함)** | Bearer 토큰 없으면 기동 거부, 비루프백은 토큰 필수(플랫폼 강제) |
| 자체 MCP 서버 프레임워크 | 없음 | frozen MCPilot0001 Runtime·Transport 그대로 사용 |
| MCPilot0001 Module SDK | 호환 (구조 동일) | \`McpModule\`·\`ToolDefinition\`·\`ToolResult\`·\`ExecutionContext\` 구조; 실제 Runtime 등록으로 검증 |
| Schema validator | Ajv 2020-12 strict (MCPilot0001 SchemaStore) | 124/124 등록 통과, 호출 출력은 \`outputValidator\`로 실제 검증 |
| \`MCPilot0001\` core 수정 | **없음** | read-only 참조만 |

## 4. 연결 대상(client) 상태

| client | 상태 | 비고 |
| --- | --- | --- |
| 공식 MCP SDK client 1.32.2 (표준 transport) | **TESTED PASS** | stdio + Streamable HTTP 모두 실호출 |
| HDAI / HD2AI | **NOT RUN (B/소비자 레포 PO 승인 필요)** | 기존 MCP client 등록·발견·실행 인터페이스는 \`CLIENT_CONNECTION_GUIDE.md\` 참조 |
| CHAI / CH2AI | **NOT RUN (B/소비자 레포 PO 승인 필요)** | 동일 |
| 실모델(LLM) E2E | **NOT RUN** | 모델 없는 표준 전송 증거만 확보 |

## 5. 미검증 · 차단

- 소비자 레포(HDAI/HD2AI/CHAI/CH2AI) 변경·실연결은 각 레포 PO 별도 승인 범위라 이번 A에서는 수행하지 않았다(\`NOT RUN\`).
- \`MCPilot0001\`은 비공개 동결 저장소로, 공개 CI에는 존재하지 않는다 → \`vitest\` compat 테스트는 \`MCPILOT_DIR\` 미설정 시 skip이며, 증빙은 E2E 실행 결과 JSON에 남긴다.
- Workbench/Desktop GUI 통합(모듈 on/off UI, 파일 등록 UI)은 Pickle B 범위다.
`;

await mkdir(outDir, { recursive: true });
await writeFile(join(outDir, 'TOOL_INVENTORY.json'), `${JSON.stringify(inventory, null, 2)}\n`);
await writeFile(join(outDir, 'TOOL_INVENTORY.md'), `${inventoryLines.join('\n')}\n`);
await writeFile(join(outDir, 'CAPABILITY_MATRIX_MCP.md'), capabilityMatrix);

process.stdout.write(
  `wrote TOOL_INVENTORY.json, TOOL_INVENTORY.md, CAPABILITY_MATRIX_MCP.md (tools=${tools.length}, digest=${list.digest})\n`,
);
