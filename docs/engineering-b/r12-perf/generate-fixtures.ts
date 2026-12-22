/**
 * R1.2 B-3 — 대형 문서 성능 기준선용 합성 픽스처 생성기.
 *
 * 10MB / 30MB / 50MB 목표 3등급 × PPTX·DOCX·XLSX를 **결정적**으로 만든다.
 * 큰 바이너리는 저장소에 커밋하지 않는다 — 이 스크립트와 메타 JSON만 커밋하고,
 * 산출물은 기본 `tmp/r12-perf/`(gitignore)에 쓴다.
 *
 * 텍스트는 PRNG 기반 base64(압축률이 낮은 고엔트로피 문자열)이라 파일 크기가 의도대로 커진다.
 * 슬라이드·문단·행 수와 텍스트 길이는 `TIERS`에 명시한다.
 *
 * 실행(50MB 등급은 힙 여유를 위해 NODE_OPTIONS 권장):
 *   NODE_OPTIONS=--max-old-space-size=2048 npx tsx docs/engineering-b/r12-perf/generate-fixtures.ts
 *   npx tsx docs/engineering-b/r12-perf/generate-fixtures.ts --out tmp/r12-perf --meta docs/engineering-b/r12-perf/fixtures-meta.json
 */
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../..');

const args = process.argv.slice(2);
function argValue(flag: string, fallback: string): string {
  const index = args.indexOf(flag);
  if (index < 0) return fallback;
  return args[index + 1] ?? fallback;
}
const outDir = resolve(repoRoot, argValue('--out', 'tmp/r12-perf'));
const metaPath = resolve(repoRoot, argValue('--meta', 'docs/engineering-b/r12-perf/fixtures-meta.json'));

const BASE_SEED = 20261222;

interface TierSpec {
  readonly id: '10MB' | '30MB' | '50MB';
  readonly targetBytes: number;
  readonly seed: number;
  readonly seedOffset: number;
  readonly xlsx: { readonly rows: number; readonly cols: number; readonly cellChars: number };
  readonly docx: { readonly paragraphs: number; readonly runsPerParagraph: number; readonly runChars: number };
  readonly pptx: {
    readonly slides: number;
    readonly shapesPerSlide: number;
    readonly paragraphsPerShape: number;
    readonly runsPerParagraph: number;
    readonly runChars: number;
  };
}

/**
 * 카운트는 파일 크기 목표와 문서 구조 복잡도를 함께 만족하도록 고른 값이다.
 * - XLSX: 행 수 × 6열, 셀 하나가 긴 고엔트로피 문자열(셀 개체 수는 적게, 바이트는 크게).
 * - DOCX: 문단 수 × 4런 × 런 길이의 본문 텍스트 + 고엔트로피 미디어 파트(압축률 1에 가까운 바이트).
 *  10MB 순수 텍스트 단일 페이지는 DOCX 프리뷰가 한 장에 전부 조판하다 Chromium 렌더러가 OOM으로 죽어(실측),
 *  실제 대형 문서처럼 이미지 바이트 + 적정 문단 수로 크기를 맞춘다.
 * - PPTX: 슬라이드 수 × 도형 1개 × 문단 1개 × 런 수(슬라이드 수보다 텍스트 바이트가 크게).
 */
const TIERS: readonly TierSpec[] = [
  {
    id: '10MB',
    targetBytes: 10 * 1024 * 1024,
    seed: BASE_SEED,
    seedOffset: 0,
    xlsx: { rows: 1000, cols: 6, cellChars: 2100 },
    docx: { paragraphs: 400, runsPerParagraph: 4, runChars: 400 },
    pptx: { slides: 40, shapesPerSlide: 1, paragraphsPerShape: 1, runsPerParagraph: 40, runChars: 7900 },
  },
  {
    id: '30MB',
    targetBytes: 30 * 1024 * 1024,
    seed: BASE_SEED,
    seedOffset: 1,
    xlsx: { rows: 3000, cols: 6, cellChars: 2100 },
    docx: { paragraphs: 1200, runsPerParagraph: 4, runChars: 400 },
    pptx: { slides: 120, shapesPerSlide: 1, paragraphsPerShape: 1, runsPerParagraph: 40, runChars: 7900 },
  },
  {
    id: '50MB',
    targetBytes: 50 * 1024 * 1024,
    seed: BASE_SEED,
    seedOffset: 2,
    xlsx: { rows: 5000, cols: 6, cellChars: 2100 },
    docx: { paragraphs: 2000, runsPerParagraph: 4, runChars: 400 },
    pptx: { slides: 200, shapesPerSlide: 1, paragraphsPerShape: 1, runsPerParagraph: 40, runChars: 7900 },
  },
];

/** 결정적 xorshift32 PRNG. */
function makePrng(seed: number): () => number {
  let state = seed >>> 0 || 0x9e3779b9;
  return () => {
    state ^= state << 13;
    state >>>= 0;
    state ^= state >>> 17;
    state ^= state << 5;
    state >>>= 0;
    return state;
  };
}

/**
 * 고엔트로피 XML 안전 문자 스트림 — 출력 가능한 ASCII에서 `<`, `>`, `&`, 인용부호를 뺀 90자.
 * base64(6bit/char)보다 문자당 엔트로피가 높아(≈6.5bit) 압축률이 0.82 부근이다 —
 * 50MiB 압축 파일의 단일 XML 파트를 64MiB 미만으로 유지하기 위한 선택이다.
 * 메모리를 아끼려 큰 풀을 만들지 않고 요청된 길이만큼 즉석에서 생성한다.
 */
const TOKEN_ALPHABET_BYTES = Uint8Array.from(
  Array.from({ length: 0x7e - 0x21 + 1 }, (_, index) => 0x21 + index).filter(
    (code) => ![0x3c, 0x3e, 0x26, 0x22, 0x27].includes(code),
  ),
);

interface TokenSource {
  take(length: number): string;
}

function createTokenSource(seed: number): TokenSource {
  const prng = makePrng(seed);
  const alphabet = TOKEN_ALPHABET_BYTES;
  return {
    take(length: number): string {
      const buffer = Buffer.allocUnsafe(length);
      for (let index = 0; index < length; index += 1) {
        // 64자마다 공백 — 실제 산문처럼 단어 경계를 만들어 브라우저 줄바꿈 비용을 현실화한다.
        buffer[index] = index % 64 === 63 ? 0x20 : (alphabet[prng() % alphabet.length] as number);
      }
      return buffer.toString('latin1');
    },
  };
}

function columnLetters(index: number): string {
  let n = index;
  let label = '';
  do {
    label = String.fromCharCode(65 + (n % 26)) + label;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return label;
}

const XML_DECL = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`;

function buildXlsx(spec: TierSpec): { bytes: Uint8Array; meta: Record<string, unknown> } {
  const template = new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/xlsx/golden/01-minimal.xlsx')));
  const z = unzipSync(template) as Record<string, Uint8Array>;
  const pool = createTokenSource((spec.seed + spec.seedOffset) ^ 0x5858);
  const { rows, cols, cellChars } = spec.xlsx;
  const rowsXml: string[] = [];
  for (let row = 1; row <= rows; row += 1) {
    const cells: string[] = [];
    for (let col = 0; col < cols; col += 1) {
      const ref = `${columnLetters(col)}${row}`;
      // A1은 편집 측정용 짧은 제목 — 나머지 셀은 고엔트로피 긴 문자열이다.
      const token = row === 1 && col === 0 ? 'R1.2 synthetic workbook' : pool.take(cellChars);
      cells.push(`<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${token}</t></is></c>`);
    }
    rowsXml.push(`<row r="${row}">${cells.join('')}</row>`);
  }
  const sheetXml =
    `${XML_DECL}` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    `<dimension ref="A1:${columnLetters(cols - 1)}${rows}"/>` +
    `<sheetData>${rowsXml.join('')}</sheetData></worksheet>`;
  z['xl/worksheets/sheet1.xml'] = strToU8(sheetXml);
  const bytes = zipSync(z as never, { level: 6 });
  return {
    bytes,
    meta: {
      rows,
      cols,
      cells: rows * cols,
      cellChars,
    },
  };
}

function buildDocx(spec: TierSpec): { bytes: Uint8Array; meta: Record<string, unknown> } {
  const template = new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/docx/golden/01-minimal.docx')));
  const z = unzipSync(template) as Record<string, Uint8Array>;
  const original = strFromU8(z['word/document.xml'] as Uint8Array);
  const bodyOpenEnd = original.indexOf('<w:body>') + '<w:body>'.length;
  const sectPrMatch = /<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(original);
  if (bodyOpenEnd < 0 || sectPrMatch === null) throw new Error('DOCX 템플릿에서 w:body/sectPr를 찾지 못했습니다.');
  const prefix = original.slice(0, bodyOpenEnd);
  const sectPr = sectPrMatch[0];
  const pool = createTokenSource((spec.seed + spec.seedOffset) ^ 0x444f);
  const { paragraphs, runsPerParagraph, runChars } = spec.docx;
  const parts: string[] = [prefix];
  for (let index = 0; index < paragraphs; index += 1) {
    // 첫 문단은 편집 측정용 짧은 제목 — 나머지 문단은 고엔트로피 런들이다.
    if (index === 0) {
      parts.push('<w:p><w:r><w:t xml:space="preserve">R1.2 synthetic document</w:t></w:r></w:p>');
      continue;
    }
    let runs = '';
    for (let run = 0; run < runsPerParagraph; run += 1) {
      runs += `<w:r><w:t xml:space="preserve">${pool.take(runChars)}</w:t></w:r>`;
    }
    parts.push(`<w:p>${runs}</w:p>`);
  }
  parts.push(sectPr, '</w:body></w:document>');
  z['word/document.xml'] = strToU8(parts.join(''));

  // 파일 크기 목표는 고엔트로피 미디어 파트로 채운다(압축률≈1). MJPG/JPEG Default ContentType은 템플릿에 있다.
  const relsKey = 'word/_rels/document.xml.rels';
  const originalRels = strFromU8(z[relsKey] as Uint8Array);
  if (!originalRels.includes('rIdR12Payload')) {
    z[relsKey] = strToU8(
      originalRels.replace(
        '</Relationships>',
        '<Relationship Id="rIdR12Payload" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/r12-payload.jpeg"/></Relationships>',
      ),
    );
  }
  const payloadKey = 'word/media/r12-payload.jpeg';
  const prng = makePrng((spec.seed + spec.seedOffset) ^ 0x444d);
  const buildWithPayload = (length: number): Uint8Array => {
    if (length > 0) {
      const payload = Buffer.allocUnsafe(length);
      for (let index = 0; index < length; index += 4) {
        const word = prng();
        payload[index] = word & 0xff;
        if (index + 1 < length) payload[index + 1] = (word >>> 8) & 0xff;
        if (index + 2 < length) payload[index + 2] = (word >>> 16) & 0xff;
        if (index + 3 < length) payload[index + 3] = (word >>> 24) & 0xff;
      }
      z[payloadKey] = new Uint8Array(payload.buffer, payload.byteOffset, payload.byteLength);
    } else {
      delete z[payloadKey];
    }
    return zipSync(z as never, { level: 6 });
  };
  // 먼저 페이로드 없이 크기를 잰 뒤, 목표와의 차이만큼 고엔트로피 바이트를 더한다(오버헤드 보정 2회).
  delete z[payloadKey];
  const baseSize = zipSync(z as never, { level: 6 }).byteLength;
  let payloadLength = Math.max(0, spec.targetBytes - baseSize - 256);
  let bytes = buildWithPayload(payloadLength);
  for (let attempt = 0; attempt < 2; attempt += 1) {
    const diff = spec.targetBytes - bytes.byteLength;
    if (Math.abs(diff) < 4096) break;
    payloadLength = Math.max(0, payloadLength + diff);
    bytes = buildWithPayload(payloadLength);
  }
  return {
    bytes,
    meta: {
      paragraphs,
      runsPerParagraph,
      runChars,
      runs: paragraphs * runsPerParagraph,
      textChars: paragraphs * runsPerParagraph * runChars,
      embeddedMediaBytes: payloadLength,
      embeddedMediaPart: payloadKey,
    },
  };
}

function buildPptx(spec: TierSpec): { bytes: Uint8Array; meta: Record<string, unknown> } {
  const template = new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/pptx/golden/01-minimal.pptx')));
  const z = unzipSync(template) as Record<string, Uint8Array>;
  const pool = createTokenSource((spec.seed + spec.seedOffset) ^ 0x5050);
  const { slides, shapesPerSlide, paragraphsPerShape, runsPerParagraph, runChars } = spec.pptx;

  // 기존 slide1 관련 파트를 지우고 원하는 슬라이드 수만큼 새로 만든다.
  for (const name of Object.keys(z)) {
    if (/^ppt\/slides\/slide\d+\.xml$/.test(name) || /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/.test(name)) delete z[name];
  }

  const presentationXml = strFromU8(z['ppt/presentation.xml'] as Uint8Array);
  const relsXml = strFromU8(z['ppt/_rels/presentation.xml.rels'] as Uint8Array);
  const contentTypesXml = strFromU8(z['[Content_Types].xml'] as Uint8Array);

  const slideIdItems: string[] = [];
  const slideRels: string[] = [];
  const contentOverrides: string[] = [];
  const slideMeta: Array<{ slide: number; shapes: number; paragraphs: number; runs: number; chars: number }> = [];

  for (let slide = 1; slide <= slides; slide += 1) {
    const relId = `rId${100 + slide}`;
    slideIdItems.push(`<p:sldId id="${255 + slide}" r:id="${relId}"/>`);
    slideRels.push(
      `<Relationship Id="${relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${slide}.xml"/>`,
    );
    contentOverrides.push(
      `<Override PartName="/ppt/slides/slide${slide}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
    );

    const shapes: string[] = [];
    // 첫 도형(id=2)은 편집 측정용 짧은 제목, 나머지는 긴 고엔트로피 텍스트 상자다.
    shapes.push(
      `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title ${slide}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
        `<p:spPr><a:xfrm><a:off x="457200" y="274320"/><a:ext cx="8229600" cy="548640"/></a:xfrm>` +
        `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
        `<p:txBody><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR"/><a:t>Slide ${slide} title</a:t></a:r></a:p></p:txBody></p:sp>`,
    );
    for (let shapeIndex = 0; shapeIndex < shapesPerSlide; shapeIndex += 1) {
      const shapeId = 3 + shapeIndex;
      const paragraphs: string[] = [];
      for (let paragraphIndex = 0; paragraphIndex < paragraphsPerShape; paragraphIndex += 1) {
        const runs: string[] = [];
        for (let runIndex = 0; runIndex < runsPerParagraph; runIndex += 1) {
          runs.push(`<a:r><a:rPr lang="ko-KR"/><a:t>${pool.take(runChars)}</a:t></a:r>`);
        }
        paragraphs.push(`<a:p>${runs.join('')}</a:p>`);
      }
      const y = 1097280 + shapeIndex * 740000;
      shapes.push(
        `<p:sp><p:nvSpPr><p:cNvPr id="${shapeId}" name="TextBox ${shapeId}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
          `<p:spPr><a:xfrm><a:off x="457200" y="${y}"/><a:ext cx="8229600" cy="640080"/></a:xfrm>` +
          `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
          `<p:txBody><a:bodyPr wrap="none"/><a:lstStyle/>${paragraphs.join('')}</p:txBody></p:sp>`,
      );
    }
    const slideXml =
      `${XML_DECL}` +
      `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
      `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ` +
      `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
      `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
      `<p:grpSpPr/>${shapes.join('')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
    z[`ppt/slides/slide${slide}.xml`] = strToU8(slideXml);
    z[`ppt/slides/_rels/slide${slide}.xml.rels`] = strToU8(
      `${XML_DECL}` +
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` +
        `</Relationships>`,
    );
    slideMeta.push({
      slide,
      shapes: shapesPerSlide + 1,
      paragraphs: 1 + shapesPerSlide * paragraphsPerShape,
      runs: 1 + shapesPerSlide * paragraphsPerShape * runsPerParagraph,
      chars: 1 + shapesPerSlide * paragraphsPerShape * runsPerParagraph * runChars,
    });
  }

  // 기존 slide1 sldId 및 관계·Override 제거 후 새 목록으로 교체.
  const nextPresentation = presentationXml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, `<p:sldIdLst>${slideIdItems.join('')}</p:sldIdLst>`);
  const nextRels = relsXml
    .replace(/<Relationship\b[^>]*Type="[^"]*\/slide"[^>]*\/>/g, '')
    .replace(/<\/Relationships>/, `${slideRels.join('')}</Relationships>`);
  const nextTypes = contentTypesXml
    .replace(/<Override\b[^>]*PartName="\/ppt\/slides\/slide\d+\.xml"[^>]*\/>/g, '')
    .replace(/<\/Types>/, `${contentOverrides.join('')}</Types>`);
  z['ppt/presentation.xml'] = strToU8(nextPresentation);
  z['ppt/_rels/presentation.xml.rels'] = strToU8(nextRels);
  z['[Content_Types].xml'] = strToU8(nextTypes);

  const bytes = zipSync(z as never, { level: 6 });
  const totalRuns = slides * (1 + shapesPerSlide * paragraphsPerShape * runsPerParagraph);
  return {
    bytes,
    meta: {
      slides,
      shapesPerSlide: shapesPerSlide + 1,
      paragraphsPerShape,
      runsPerParagraph,
      runChars,
      totalRuns,
      slidesDetail: slideMeta.length,
    },
  };
}

function main(): void {
  mkdirSync(outDir, { recursive: true });
  const fixtures: Array<Record<string, unknown>> = [];
  for (const tier of TIERS) {
    for (const format of ['xlsx', 'docx', 'pptx'] as const) {
      const built = format === 'xlsx' ? buildXlsx(tier) : format === 'docx' ? buildDocx(tier) : buildPptx(tier);
      const fileName = `r12-${tier.id.toLowerCase()}-${format}.${format}`;
      const outPath = resolve(outDir, fileName);
      writeFileSync(outPath, built.bytes);
      fixtures.push({
        tier: tier.id,
        format,
        fileName,
        targetBytes: tier.targetBytes,
        actualBytes: built.bytes.byteLength,
        actualMB: Number((built.bytes.byteLength / (1024 * 1024)).toFixed(2)),
        targetMB: Number((tier.targetBytes / (1024 * 1024)).toFixed(2)),
        seed: tier.seed,
        ...built.meta,
      });
      console.log(`${fileName}: ${(built.bytes.byteLength / (1024 * 1024)).toFixed(2)} MB (target ${(tier.targetBytes / (1024 * 1024)).toFixed(0)} MB)`);
    }
  }
  const meta = {
    schema: 'pkpilot0026.r12.perf-fixtures/v1',
    generatedBy: 'docs/engineering-b/r12-perf/generate-fixtures.ts',
    generatedAt: new Date().toISOString(),
    note:
      '대형 바이너리는 커밋하지 않는다. 생성기는 결정적 PRNG(base64 고엔트로피 텍스트)로 같은 카운트·같은 크기 등급을 만든다. ' +
      '파일 바이트(압축 후 크기)는 ZIP 타임스탬프 등으로 미세하게 달라질 수 있다.',
    tiers: TIERS.map((tier) => ({ id: tier.id, targetBytes: tier.targetBytes, targetMB: tier.targetBytes / (1024 * 1024) })),
    fixtures,
  };
  mkdirSync(dirname(metaPath), { recursive: true });
  writeFileSync(metaPath, `${JSON.stringify(meta, null, 2)}\n`);
  console.log(`meta: ${metaPath}`);
  console.log(`out: ${outDir}`);
}

main();
