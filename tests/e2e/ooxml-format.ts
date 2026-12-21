/**
 * E2E용 최소 OOXML(ZIP) 읽기·런 서식 추출 헬퍼 — 외부 패키지 없이 node:zlib만 쓴다.
 *
 * 저장(download)된 `.docx`/`.pptx` 바이트에서 `word/document.xml`·`ppt/slides/slideN.xml`을
 * 꺼내 문단/도형의 런 텍스트와 `rPr`를 순서대로 읽는다. 서식 보존 회귀 테스트 전용이다.
 */
import { inflateRawSync } from 'node:zlib';

function u16(bytes: Uint8Array, offset: number): number {
  return bytes[offset]! | (bytes[offset + 1]! << 8);
}

function u32(bytes: Uint8Array, offset: number): number {
  return (bytes[offset]! | (bytes[offset + 1]! << 8) | (bytes[offset + 2]! << 16) | (bytes[offset + 3]! << 24)) >>> 0;
}

/** ZIP 중앙 디렉터리를 읽어 `경로 → 압축 해제된 바이트` 맵을 돌려준다. */
export function readZipEntries(bytes: Uint8Array): Map<string, Uint8Array> {
  const eocdLimit = Math.max(0, bytes.length - 65_557);
  let eocd = -1;
  for (let offset = bytes.length - 22; offset >= eocdLimit; offset -= 1) {
    if (u32(bytes, offset) === 0x06054b50) {
      eocd = offset;
      break;
    }
  }
  if (eocd < 0) throw new Error('ZIP EOCD를 찾지 못했다');
  const entryCount = u16(bytes, eocd + 10);
  let cursor = u32(bytes, eocd + 16);
  const entries = new Map<string, Uint8Array>();
  for (let index = 0; index < entryCount; index += 1) {
    if (u32(bytes, cursor) !== 0x02014b50) throw new Error('ZIP 중앙 디렉터리 시그니처가 아니다');
    const method = u16(bytes, cursor + 10);
    const compressedSize = u32(bytes, cursor + 20);
    const nameLength = u16(bytes, cursor + 28);
    const extraLength = u16(bytes, cursor + 30);
    const commentLength = u16(bytes, cursor + 32);
    const localOffset = u32(bytes, cursor + 42);
    const name = Buffer.from(bytes.subarray(cursor + 46, cursor + 46 + nameLength)).toString('utf8');
    cursor += 46 + nameLength + extraLength + commentLength;

    if (u32(bytes, localOffset) !== 0x04034b50) throw new Error(`ZIP 로컬 헤더 시그니처 오류: ${name}`);
    const localNameLength = u16(bytes, localOffset + 26);
    const localExtraLength = u16(bytes, localOffset + 28);
    const dataStart = localOffset + 30 + localNameLength + localExtraLength;
    const data = bytes.subarray(dataStart, dataStart + compressedSize);
    if (method === 0) entries.set(name, new Uint8Array(data));
    else if (method === 8) entries.set(name, new Uint8Array(inflateRawSync(data)));
    else throw new Error(`지원하지 않는 ZIP 압축 방식 ${method}: ${name}`);
  }
  return entries;
}

export function zipText(bytes: Uint8Array, path: string): string {
  const data = readZipEntries(bytes).get(path);
  if (data === undefined) throw new Error(`${path} 파트가 ZIP에 없다`);
  return Buffer.from(data).toString('utf8');
}

export interface RunSpan {
  readonly text: string;
  readonly rPr: string;
}

function decodeXmlText(raw: string): string {
  return raw
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function extractRuns(paragraph: string, tag: 'w' | 'a'): RunSpan[] {
  const runs: RunSpan[] = [];
  const runPattern = new RegExp(`<${tag}:r\\b[^>]*>[\\s\\S]*?<\\/${tag}:r>`, 'g');
  const rPrPattern = new RegExp(`<${tag}:rPr\\b[^>]*>[\\s\\S]*?<\\/${tag}:rPr>|<${tag}:rPr\\b[^>]*\\/>`);
  const textPattern = new RegExp(`<${tag}:t\\b[^>]*>([\\s\\S]*?)<\\/${tag}:t>`);
  for (const match of paragraph.matchAll(runPattern)) {
    const raw = match[0];
    runs.push({
      text: decodeXmlText(textPattern.exec(raw)?.[1] ?? ''),
      rPr: rPrPattern.exec(raw)?.[0] ?? '',
    });
  }
  return runs;
}

/** DOCX 본문 직계 문단(index 0-based — 표 안 문단·`w:tbl` 블록은 건너뛴다). */
export function docxParagraphXml(documentXml: string, targetIndex: number): string {
  const bodyStart = documentXml.indexOf('<w:body>');
  if (bodyStart < 0) throw new Error('w:body가 없다');
  const body = documentXml.slice(bodyStart + '<w:body>'.length);
  let cursor = 0;
  let index = 0;
  while (cursor < body.length) {
    const match = /<w:(p|tbl)\b[^>]*?(\/?)>/g;
    match.lastIndex = cursor;
    const next = match.exec(body);
    if (next === null) break;
    if (next[1] === 'tbl') {
      const close = body.indexOf('</w:tbl>', next.index);
      if (close < 0) break;
      cursor = close + '</w:tbl>'.length;
      continue;
    }
    if (next[2] === '/') {
      if (index === targetIndex) return next[0];
      index += 1;
      cursor = next.index + next[0].length;
      continue;
    }
    const close = body.indexOf('</w:p>', next.index);
    if (close < 0) break;
    const paragraph = body.slice(next.index, close + '</w:p>'.length);
    if (index === targetIndex) return paragraph;
    index += 1;
    cursor = close + '</w:p>'.length;
  }
  throw new Error(`본문 문단 ${targetIndex}번을 찾지 못했다`);
}

/** DOCX 문단의 런 목록(하이퍼링크 래퍼 안의 런도 문서 순서로 포함). */
export function docxParagraphRuns(documentXml: string, paragraphIndex: number): RunSpan[] {
  return extractRuns(docxParagraphXml(documentXml, paragraphIndex), 'w');
}

/** PPTX 슬라이드 도형(`p:cNvPr id`)의 문단별 런 목록. */
export function pptxShapeParagraphRuns(slideXml: string, shapeId: string): RunSpan[][] {
  const shapeStart = slideXml.indexOf(`<p:cNvPr id="${shapeId}"`);
  if (shapeStart < 0) throw new Error(`도형 ${shapeId}를 찾지 못했다`);
  const txStart = slideXml.indexOf('<p:txBody>', shapeStart);
  if (txStart < 0) throw new Error(`도형 ${shapeId}에 txBody가 없다`);
  const txEnd = slideXml.indexOf('</p:txBody>', txStart);
  const txBody = slideXml.slice(txStart, txEnd);
  const paragraphs: RunSpan[][] = [];
  for (const match of txBody.matchAll(/<a:p\b[^>]*>[\s\S]*?<\/a:p>/g)) {
    paragraphs.push(extractRuns(match[0], 'a'));
  }
  return paragraphs;
}

/** PPTX 슬라이드 도형(`p:cNvPr id`)의 문단(`a:p`) 원문 XML 목록 — 서식 보존을 원문과 직접 대조한다. */
export function pptxShapeParagraphXmls(slideXml: string, shapeId: string): string[] {
  const shapeStart = slideXml.indexOf(`<p:cNvPr id="${shapeId}"`);
  if (shapeStart < 0) throw new Error(`도형 ${shapeId}를 찾지 못했다`);
  const txStart = slideXml.indexOf('<p:txBody>', shapeStart);
  if (txStart < 0) throw new Error(`도형 ${shapeId}에 txBody가 없다`);
  const txEnd = slideXml.indexOf('</p:txBody>', txStart);
  const txBody = slideXml.slice(txStart, txEnd);
  return [...txBody.matchAll(/<a:p\b[^>]*>[\s\S]*?<\/a:p>/g)].map((match) => match[0]);
}

/** 문단 XML의 단락 서식 `a:pPr` 원문(없으면 빈 문자열). */
export function pptxParagraphPPr(paragraphXml: string): string {
  return /<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>|<a:pPr\b[^>]*\/>/.exec(paragraphXml)?.[0] ?? '';
}
