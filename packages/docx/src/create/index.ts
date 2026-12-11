/**
 * DOCX **생성** 경로 — `docx@9.16.2` (MIT).
 *
 * `@pkpilot0026/docx` 본 엔트리와 분리되어 있다. 생성 라이브러리는 자기 모델 밖의 객체를
 * 표현할 수 없으므로 **가져온 문서 편집에 쓰지 않는다**(재생성 시 표·이미지·헤더 유실,
 * WO-0000A A005 실측). 새 문서 생성에만 쓴다.
 *
 * 결정론(WO-0002A A201): `docx`는 `docProps/core.xml`의 `dcterms:created`/`modified`를
 * 호출 시각으로 쓴다. 그대로 두면 같은 입력이 매번 다른 바이트가 되므로, 생성 직후 코어
 * 속성의 시각만 **고정값(또는 호출자가 준 값)**으로 정규화한다. 내용 파트는 건드리지 않는다.
 */

import { Document, Packer, Paragraph, TextRun, HeadingLevel } from 'docx';

import { PackageError, partText, textBytes, unzipMap, zipParts } from '@pkpilot0026/opc';
import { validateSchema } from '@pkpilot0026/core';

import { DOCX_CREATE_INPUT_SCHEMA } from '../schemas.js';

export interface CreateParagraphSpec {
  text: string;
  heading?: boolean;
  bold?: boolean;
}

export interface CreateDocxSpec {
  title?: string;
  author?: string;
  paragraphs?: CreateParagraphSpec[];
  /** 코어 속성의 생성·수정 시각(ISO-8601). 기본값은 고정 epoch — 같은 입력은 같은 바이트. */
  createdAt?: string;
}

const DEFAULT_PARAGRAPHS: CreateParagraphSpec[] = [
  { text: 'Office Standalone', heading: true },
  { text: '이 문서는 @pkpilot0026/docx/create가 생성했다.' },
];

/** 고정 타임스탬프 — 바이트 결정론의 기준. */
export const DEFAULT_DOCX_TIMESTAMP = '2026-01-01T00:00:00Z' as const;

/**
 * 새 DOCX를 만든다. 기존 문서를 입력받지 않는다(재구성 경로를 만들지 않기 위해서).
 * 반환값은 OPC 바이트이며 이후 편집은 `DocxDocument`가 맡는다.
 */
export async function createDocx(spec: CreateDocxSpec = {}): Promise<Uint8Array> {
  // 생성도 계약 함수다 — 라이브러리를 부르기 전에 입력 스키마로 검증한다(A504).
  const validation = validateSchema(spec, DOCX_CREATE_INPUT_SCHEMA);
  if (!validation.ok) {
    throw new PackageError('INVALID_REQUEST', `생성 요청이 스키마를 위반했다: ${validation.violations.map((entry) => `${entry.path} ${entry.message}`).join('; ')}`, {
      details: { violations: validation.violations },
    });
  }
  const paragraphs = spec.paragraphs && spec.paragraphs.length > 0 ? spec.paragraphs : DEFAULT_PARAGRAPHS;
  const children = paragraphs.map(
    (paragraph) =>
      new Paragraph({
        ...(paragraph.heading ? { heading: HeadingLevel.HEADING_1 } : {}),
        children: [new TextRun({ text: paragraph.text, ...(paragraph.bold ? { bold: true } : {}) })],
      }),
  );

  const document = new Document({
    title: spec.title ?? 'Office Standalone',
    creator: spec.author ?? 'HD2Lab',
    sections: [{ children }],
  });

  const buffer = await Packer.toArrayBuffer(document);
  if (!(buffer instanceof ArrayBuffer)) {
    throw new PackageError('INTERNAL', `docx가 예상 밖의 출력을 냈다: ${typeof buffer}`);
  }
  return normalizeCoreProperties(new Uint8Array(buffer), spec.createdAt ?? DEFAULT_DOCX_TIMESTAMP);
}

/** 코어 속성의 시각만 고정값으로 바꾸고 결정론적으로 재패키징한다. */
export function normalizeCoreProperties(bytes: Uint8Array, timestamp: string): Uint8Array {
  const parts = unzipMap(bytes);
  const core = parts.get('docProps/core.xml');
  if (!core) return bytes;
  const xml = partText(core)
    .replace(/(<dcterms:created\b[^>]*>)[^<]*(<\/dcterms:created>)/, `$1${timestamp}$2`)
    .replace(/(<dcterms:modified\b[^>]*>)[^<]*(<\/dcterms:modified>)/, `$1${timestamp}$2`);
  parts.set('docProps/core.xml', textBytes(xml));
  return zipParts([...parts.entries()].map(([name, data]) => ({ name, data })));
}
