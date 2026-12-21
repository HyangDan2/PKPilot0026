/**
 * E2E용 PPTX 픽스처 — R1.1 M-2·M-3 문단 수 변경(Enter 분할 · 선두 Backspace 병합) 수용 기준.
 *
 * `fixtures/pptx/complex-deck.pptx`의 slide3 도형 4(txBody)만 **2문단**으로 패치한다.
 *  - 문단 0: `제목` — 단락 서식 `a:pPr algn="ctr"`, 굵게 파랑 24pt 런 1개
 *  - 문단 1: `굵게`(굵게+초록 14pt) + ` 일반`(일반 회색 14pt) 혼합 2런,
 *            단락 서식 `a:pPr marL lvl="1" algn="r"` + `a:buChar char="•"`
 * 저장(download)된 `.pptx`의 `ppt/slides/slide3.xml`을 직접 파싱해 미편집 문단의
 * 런 서식(a:rPr)·단락 서식(a:pPr)이 그대로인지 단언하는 데 쓴다.
 */
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const here = dirname(fileURLToPath(import.meta.url));
export const COMPLEX_DECK_PATH = resolve(here, '../../fixtures/pptx/complex-deck.pptx');

export const MIXED_PARAGRAPH_TXBODY =
  '<p:txBody><a:bodyPr wrap="square"><a:spAutoFit/></a:bodyPr><a:lstStyle/>' +
  '<a:p><a:pPr algn="ctr"/>' +
  '<a:r><a:rPr sz="2400" b="1" i="0" u="none"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:rPr><a:t>제목</a:t></a:r>' +
  '</a:p>' +
  '<a:p><a:pPr marL="457200" lvl="1" algn="r"><a:buChar char="•"/></a:pPr>' +
  '<a:r><a:rPr sz="1400" b="1" i="0" u="none"><a:solidFill><a:srgbClr val="2E7D32"/></a:solidFill></a:rPr><a:t>굵게</a:t></a:r>' +
  '<a:r><a:rPr sz="1400" b="0" i="0" u="none"><a:solidFill><a:srgbClr val="666666"/></a:solidFill></a:rPr><a:t> 일반</a:t></a:r>' +
  '</a:p>' +
  '</p:txBody>';

/** slide3 도형 4를 2문단(앞: 제목 / 뒤: 혼합 서식 + 단락 서식)으로 패치한 `.pptx` 바이트. */
export function mixedParagraphDeck(): Uint8Array {
  const files = unzipSync(new Uint8Array(readFileSync(COMPLEX_DECK_PATH)));
  const slide3 = strFromU8(files['ppt/slides/slide3.xml']!);
  const shapeStart = slide3.indexOf('<p:cNvPr id="4"');
  if (shapeStart < 0) throw new Error('complex-deck slide3 도형 4를 찾지 못했다');
  const txStart = slide3.indexOf('<p:txBody>', shapeStart);
  const txEnd = slide3.indexOf('</p:txBody>', txStart) + '</p:txBody>'.length;
  files['ppt/slides/slide3.xml'] = strToU8(slide3.slice(0, txStart) + MIXED_PARAGRAPH_TXBODY + slide3.slice(txEnd));
  return zipSync(files);
}
