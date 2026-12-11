/**
 * DOCX **생성** 경로 — `docx@9.16.2` (MIT).
 *
 * `@pkpilot0026/docx` 본 엔트리와 분리되어 있다. 생성 라이브러리는 자기 모델 밖의 객체를
 * 표현할 수 없으므로 **가져온 문서 편집에 쓰지 않는다**(재생성 시 표·이미지·헤더 유실,
 * WO-0000A A005 실측). 새 문서 생성에만 쓴다.
 */

import { Document, Packer, Paragraph, TextRun, HeadingLevel } from 'docx';

import { PackageError } from '@pkpilot0026/opc';

export interface CreateParagraphSpec {
  text: string;
  heading?: boolean;
  bold?: boolean;
}

export interface CreateDocxSpec {
  title?: string;
  author?: string;
  paragraphs?: CreateParagraphSpec[];
}

const DEFAULT_PARAGRAPHS: CreateParagraphSpec[] = [
  { text: 'Office Standalone', heading: true },
  { text: '이 문서는 @pkpilot0026/docx/create가 생성했다.' },
];

/**
 * 새 DOCX를 만든다. 기존 문서를 입력받지 않는다(재구성 경로를 만들지 않기 위해서).
 * 반환값은 OPC 바이트이며 이후 편집은 `DocxDocument`가 맡는다.
 */
export async function createDocx(spec: CreateDocxSpec = {}): Promise<Uint8Array> {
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
  return new Uint8Array(buffer);
}
