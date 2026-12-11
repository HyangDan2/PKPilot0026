/**
 * 형식별 명령 패널 사양 — B207.
 *
 * XLSX는 엔진의 `COMMAND_SPECS`를 그대로 쓰고, PPTX/DOCX는 워크벤치 어댑터 위에서
 * 실행한다. 지원하지 않는 기능은 `unsupported`로 **명시**해 실행 버튼을 막고 이유를 보여 준다.
 */
import { COMMAND_SPECS } from '@pkpilot0026/xlsx';

import type { OfficeCommandResult, OfficeDocument, OfficeKind } from './office';

export type PanelFormat = 'xlsx' | 'pptx' | 'docx';

export interface PanelParam {
  readonly name: string;
  readonly label: string;
  readonly kind: 'text' | 'number' | 'range' | 'sheet' | 'values-one-of';
  readonly placeholder?: string;
  readonly defaultValue?: string;
  readonly options?: readonly string[];
}

export interface PanelCommand {
  readonly name: string;
  readonly label: string;
  readonly description: string;
  readonly format: PanelFormat;
  readonly status: 'supported' | 'partial' | 'unsupported';
  readonly statusNote?: string;
  readonly params: readonly PanelParam[];
}

/** XLSX 명령 사양(엔진 정의 → 패널 표기). */
export function xlsxPanelCommands(): PanelCommand[] {
  return COMMAND_SPECS.map((spec) => ({
    name: spec.name,
    label: spec.label,
    description: spec.description,
    format: 'xlsx' as const,
    status: spec.status ?? 'supported',
    ...(spec.statusNote === undefined ? {} : { statusNote: spec.statusNote }),
    params: spec.params.map((param) => ({
      name: param.name,
      label: param.label,
      kind: param.kind === 'cell' ? 'text' : param.kind,
      ...(param.placeholder === undefined ? {} : { placeholder: param.placeholder }),
      ...(param.defaultValue === undefined ? {} : { defaultValue: param.defaultValue }),
      ...(param.options === undefined ? {} : { options: param.options }),
    })),
  }));
}

const OFFICE_COMMANDS: Readonly<Record<OfficeKind, readonly PanelCommand[]>> = {
  pptx: [
    {
      name: 'list-slides',
      label: '슬라이드 목록',
      description: '슬라이드·도형·런 수와 파트 이름을 나열한다.',
      format: 'pptx',
      status: 'supported',
      params: [],
    },
    {
      name: 'inspect-slide',
      label: '슬라이드 검사',
      description: '지정한 슬라이드의 도형·표·텍스트를 검사한다.',
      format: 'pptx',
      status: 'supported',
      params: [{ name: 'slide', label: '슬라이드', kind: 'number', placeholder: '1', defaultValue: '1' }],
    },
    {
      name: 'find-text',
      label: '텍스트 찾기',
      description: '모든 슬라이드에서 텍스트 런을 찾는다(부분 일치).',
      format: 'pptx',
      status: 'supported',
      params: [{ name: 'text', label: '찾을 텍스트', kind: 'text', placeholder: '예: 매출' }],
    },
    {
      name: 'replace-text',
      label: '텍스트 바꾸기',
      description: '런 경계를 넘지 않는 매치를 치환한다. 여러 런에 걸친 매치는 건너뛰고 보고한다.',
      format: 'pptx',
      status: 'partial',
      statusNote: '런 경계를 넘는 매치(여러 서식 조각)는 바꿀 수 없다 — 건너뛴 수를 보고한다.',
      params: [
        { name: 'find', label: '찾을 텍스트', kind: 'text' },
        { name: 'replace', label: '바꿀 텍스트', kind: 'text' },
      ],
    },
    {
      name: 'add-slide',
      label: '슬라이드 추가',
      description: '슬라이드 추가는 이 엔진이 지원하지 않는다.',
      format: 'pptx',
      status: 'unsupported',
      statusNote: 'Pickle A 엔진에 슬라이드 추가 API가 없다 — 새 프레젠테이션은 생성 경로로 만든다.',
      params: [],
    },
    {
      name: 'execute-function',
      label: '계약 함수 직접 실행',
      description: 'functionId와 JSON 요청으로 PPTX 엔진 함수 15종을 그대로 실행한다.',
      format: 'pptx',
      status: 'supported',
      params: [
        { name: 'functionId', label: 'functionId', kind: 'text', placeholder: '예: pptx.slide.add' },
        { name: 'request', label: '요청 JSON', kind: 'text', defaultValue: '{}' },
      ],
    },
    {
      name: 'edit-chart',
      label: '차트 편집',
      description: '차트 편집은 이 엔진이 지원하지 않는다.',
      format: 'pptx',
      status: 'unsupported',
      statusNote: '차트 파트는 보존되지만 시리즈·축 편집 API가 없다.',
      params: [],
    },
  ],
  docx: [
    {
      name: 'list-paragraphs',
      label: '문단 목록',
      description: '본문·머리글의 문단과 런 수를 나열한다.',
      format: 'docx',
      status: 'supported',
      params: [],
    },
    {
      name: 'find-text',
      label: '텍스트 찾기',
      description: '문서 전체에서 텍스트 런을 찾는다(부분 일치).',
      format: 'docx',
      status: 'supported',
      params: [{ name: 'text', label: '찾을 텍스트', kind: 'text' }],
    },
    {
      name: 'replace-text',
      label: '텍스트 바꾸기',
      description: '런 단위로 문자열을 치환한다(여러 런에 걸친 매치는 건너뜀).',
      format: 'docx',
      status: 'partial',
      statusNote: '문단이 여러 런으로 쪼개진 경우 런 내부 매치만 바꾼다.',
      params: [
        { name: 'find', label: '찾을 텍스트', kind: 'text' },
        { name: 'replace', label: '바꿀 텍스트', kind: 'text' },
      ],
    },
    {
      name: 'execute-function',
      label: '계약 함수 직접 실행',
      description: 'functionId와 JSON 요청으로 DOCX 엔진 함수 13종을 그대로 실행한다.',
      format: 'docx',
      status: 'supported',
      params: [
        { name: 'functionId', label: 'functionId', kind: 'text', placeholder: '예: docx.paragraph.insert' },
        { name: 'request', label: '요청 JSON', kind: 'text', defaultValue: '{}' },
      ],
    },
    {
      name: 'insert-image',
      label: '이미지 삽입',
      description: '이미지 삽입은 이 엔진이 지원하지 않는다.',
      format: 'docx',
      status: 'unsupported',
      statusNote: '이미지 파트는 보존되지만 삽입·교체 API가 없다.',
      params: [],
    },
    {
      name: 'add-table',
      label: '표 추가',
      description: '표 추가는 이 엔진이 지원하지 않는다.',
      format: 'docx',
      status: 'unsupported',
      statusNote: '표 셀 텍스트 편집은 되지만 표 구조 추가는 지원하지 않는다.',
      params: [],
    },
  ],
};

/** 현재 형식에서 보여 줄 명령 목록(미지원 포함). */
export function panelCommands(format: PanelFormat): PanelCommand[] {
  if (format === 'xlsx') return xlsxPanelCommands();
  return OFFICE_COMMANDS[format].map((command) => ({ ...command }));
}

/** PPTX/DOCX 명령 실행. 미지원 명령은 오류를 던진다. */
export async function runOfficeCommand(
  doc: OfficeDocument,
  name: string,
  args: Readonly<Record<string, string>>,
): Promise<OfficeCommandResult> {
  const spec = OFFICE_COMMANDS[doc.kind].find((candidate) => candidate.name === name);
  if (spec === undefined) throw new Error(`알 수 없는 명령입니다: ${name}`);
  if (spec.status === 'unsupported') {
    throw new Error(`${spec.label}은 이 형식에서 지원하지 않습니다. ${spec.statusNote ?? ''}`.trim());
  }
  const text = (key: string): string => (args[key] ?? '').trim();

  if (name === 'execute-function') {
    const functionId = text('functionId');
    if (functionId === '') throw new Error('functionId를 입력하세요.');
    let request: unknown = {};
    try {
      request = JSON.parse(args['request'] ?? '{}') as unknown;
    } catch {
      throw new Error('요청 JSON을 해석할 수 없습니다.');
    }
    const result = await doc.execute(functionId, request);
    if (!result.ok) {
      return {
        summary: `${functionId} 실패: ${result.error.code} — ${result.error.message}`,
        data: { error: result.error, unsupported: result.meta.unsupported },
      };
    }
    return {
      summary: `${functionId} · 파트 ${result.meta.changedParts.length}개 갱신 · 리비전 ${result.meta.revisionAfter.slice(0, 22)}…`,
      data: { value: result.value, changedParts: result.meta.changedParts, unsupported: result.meta.unsupported },
    };
  }
  if (name === 'list-slides') {
    const slides = doc.slides();
    return {
      summary: `${slides.length}개 구역 · 도형 ${slides.reduce((sum, slide) => sum + slide.shapeCount, 0)}개 · 런 ${slides.reduce((sum, slide) => sum + slide.runCount, 0)}개`,
      data: { slides },
    };
  }
  if (name === 'inspect-slide') {
    const requested = Number(text('slide') || '1');
    const index = Number.isFinite(requested) ? requested - 1 : 0;
    const slide = doc.slides().find((candidate) => candidate.index === index);
    if (slide === undefined) throw new Error(`슬라이드가 없습니다: ${requested}`);
    const shapes = doc.shapes(index);
    return {
      summary: `${slide.label} · 도형 ${shapes.length}개`,
      data: { slide, shapes },
    };
  }
  if (name === 'list-paragraphs') {
    const groups = doc.groups().map((group) => {
      const runs = doc.runs(group.index);
      const paragraphs = new Map<number, number>();
      for (const run of runs) paragraphs.set(run.paragraphIndex, (paragraphs.get(run.paragraphIndex) ?? 0) + 1);
      return {
        part: group.partName,
        label: group.label,
        paragraphs: paragraphs.size,
        runs: runs.length,
        tableRuns: runs.filter((run) => run.cell !== null).length,
      };
    });
    return { summary: `구역 ${groups.length}개 · 문단 ${groups.reduce((sum, group) => sum + group.paragraphs, 0)}개`, data: { groups } };
  }
  if (name === 'find-text') {
    const needle = text('text');
    if (needle === '') throw new Error('찾을 텍스트를 입력하세요.');
    const matches = doc.findText(needle);
    return {
      summary: `"${needle}" ${matches.length}건`,
      data: {
        matches: matches.slice(0, 100).map((match) => ({
          group: match.groupIndex,
          part: match.partName,
          paragraph: match.paragraphIndex,
          run: match.runIndex,
          text: match.text,
        })),
        total: matches.length,
      },
    };
  }
  if (name === 'replace-text') {
    const find = args['find'] ?? '';
    const replace = args['replace'] ?? '';
    if (find === '') throw new Error('찾을 텍스트를 입력하세요.');
    const result = await doc.replaceText(find, replace);
    return {
      summary: `"${find}" → "${replace}" · ${result.replacements}건 치환${result.skipped > 0 ? ` · 건너뜀 ${result.skipped}건` : ''}`,
      data: { find, replace, ...result },
      warnings: result.skipped > 0 ? ['런 경계를 넘는 매치는 바꾸지 못했습니다.'] : [],
    };
  }
  throw new Error(`구현되지 않은 명령입니다: ${name}`);
}
