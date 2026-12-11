/**
 * PPTX 슬라이드 패키징 — 추가 · 복제 · 삭제 · 이동 (WO-0002A A204).
 *
 * 슬라이드는 파트 하나가 아니다: `p:sldIdLst` 항목 + `presentation.xml.rels` 관계 +
 * 슬라이드 파트 + 슬라이드 관계 파트 + `[Content_Types].xml` Override가 한 묶음이다.
 * 이 모듈은 그 묶음을 **한 번에** 만들고 지운다. 댕글링 관계·콘텐츠 타입 누락은
 * `OoxmlPackage.addRelationship`/`removePart`가 이미 지키는 규칙을 그대로 쓴다.
 *
 * 슬라이드 순서는 파일명이 아니라 `p:sldIdLst`가 정한다. 새 파트 이름은 비어 있는 번호를
 * 고르므로 기존 파트를 덮어쓰지 않는다.
 */

import {
  OoxmlPackage,
  appendToSpTree,
  materializeLayoutPlaceholders,
  buildNotesSlideXml,
  insertSlideId,
  nextShapeId,
  nextSlideIdNumber,
  readSlideIdList,
  relsPartFor,
  resolveTarget,
  setShapeText,
  scanPptxShapes,
  textBytes,
  escapeXmlAttr,
  escapeXmlText,
  type Relationship,
} from '@pkpilot0026/opc';

import {
  CHART_CONTENT_TYPE,
  NOTES_MASTER_REL_TYPE,
  NOTES_SLIDE_CONTENT_TYPE,
  NOTES_SLIDE_REL_TYPE,
  PPTX_PRESENTATION_PART,
  RELS_CONTENT_TYPE,
  SLIDE_CONTENT_TYPE,
  SLIDE_LAYOUT_REL_TYPE,
  SLIDE_REL_TYPE,
} from './constants.js';

export interface SlidePackagingResult {
  partName: string;
  slideId: number;
  /** `presentation.xml`의 관계 id(문서 리비전에 종속). */
  relationshipId: string;
  layoutPartName: string | null;
  notesPartName: string | null;
  createdParts: string[];
  /** materialize된 placeholder(요청하지 않았으면 빈 배열). */
  placeholders: Array<{ type: string; shapeId: string; name: string | null; hasTitleText: boolean }>;
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** `dir/prefixN.ext` 중 비어 있는 가장 작은 N. */
export function nextPartName(pkg: OoxmlPackage, dir: string, prefix: string, extension: string): string {
  let max = 0;
  const pattern = new RegExp(`^${escapeRegExp(dir)}/${escapeRegExp(prefix)}(\\d+)\\.${escapeRegExp(extension)}$`);
  for (const name of pkg.parts.keys()) {
    const match = pattern.exec(name);
    if (match) max = Math.max(max, Number(match[1]));
  }
  return `${dir}/${prefix}${max + 1}.${extension}`;
}

/** 한 파트에서 다른 파트로 가는 상대 Target(`../slideLayouts/slideLayout7.xml`). */
export function relativeTarget(fromPart: string, toPart: string): string {
  const fromDir = fromPart.slice(0, fromPart.lastIndexOf('/'));
  const toSegments = toPart.split('/');
  const fromSegments = fromDir.length > 0 ? fromDir.split('/') : [];
  let common = 0;
  while (common < fromSegments.length && common < toSegments.length - 1 && fromSegments[common] === toSegments[common]) {
    common += 1;
  }
  const up = fromSegments.length - common;
  return `${'../'.repeat(up)}${toSegments.slice(common).join('/')}`;
}

/** 프레젠테이션이 가진 슬라이드 마스터들의 레이아웃 파트(문서 순서, 중복 제거). */
export function layoutParts(pkg: OoxmlPackage): string[] {
  const out: string[] = [];
  for (const master of pkg.relatedTargets(PPTX_PRESENTATION_PART, 'slideMaster')) {
    for (const layout of pkg.relatedTargets(master, 'slideLayout')) {
      if (!out.includes(layout)) out.push(layout);
    }
  }
  return out;
}

export function slidePartFor(pkg: OoxmlPackage, position: number): string | null {
  const presentation = pkg.xml(PPTX_PRESENTATION_PART);
  const entry = readSlideIdList(presentation).entries[position - 1];
  if (!entry) return null;
  const rel = pkg.relationshipsOf(PPTX_PRESENTATION_PART).find((candidate) => candidate.id === entry.relId);
  if (!rel) return null;
  return resolveTarget(PPTX_PRESENTATION_PART, rel);
}

function pickLayout(
  pkg: OoxmlPackage,
  options: { layoutPartName?: string; layoutIndex?: number; position?: number },
): string | null {
  const layouts = layoutParts(pkg);
  if (options.layoutPartName) return layouts.includes(options.layoutPartName) ? options.layoutPartName : null;
  if (options.layoutIndex !== undefined) return layouts[options.layoutIndex - 1] ?? null;
  const anchor = options.position !== undefined ? slidePartFor(pkg, Math.max(1, options.position - 1)) : null;
  if (anchor) {
    const rel = pkg.relationshipsOf(anchor).find((candidate) => candidate.type.endsWith('/slideLayout'));
    const target = rel ? resolveTarget(anchor, rel) : null;
    if (target) return target;
  }
  return layouts[0] ?? null;
}

function minimalRelationshipsXml(): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  );
}

function addRelationshipToXml(xml: string, rel: Relationship): string {
  const targetMode = rel.targetMode === 'External' ? ' TargetMode="External"' : '';
  const snippet = `<Relationship Id="${escapeXmlAttr(rel.id)}" Type="${escapeXmlAttr(rel.type)}" Target="${escapeXmlAttr(rel.target)}"${targetMode}/>`;
  const closeAt = xml.lastIndexOf('</Relationships>');
  return closeAt < 0 ? xml : `${xml.slice(0, closeAt)}${snippet}${xml.slice(closeAt)}`;
}

export interface AddSlideOptions {
  /** 1부터. 없으면 끝에 붙는다. */
  position?: number;
  layoutPartName?: string;
  layoutIndex?: number;
  title?: string;
  /** 레이아웃 placeholder 도형을 복제해 슬라이드에 materialize한다(기본 false). */
  materializePlaceholders?: boolean;
  /** 날짜·바닥글·슬라이드 번호 placeholder도 복제할지(기본 false). */
  includeUtilityPlaceholders?: boolean;
}

/** 새 슬라이드 XML. 제목이 있으면 텍스트 상자를 하나 만든다. */
export function buildSlideXml(title?: string): string {
  const head =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
    '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr/>';
  const close = '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';
  if (title === undefined) return `${head}${close}`;
  const shape =
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="548640" y="365760"/><a:ext cx="8046720" cy="548640"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
    '<p:txBody><a:bodyPr wrap="square"><a:spAutoFit/></a:bodyPr><a:lstStyle/>' +
    `<a:p><a:r><a:t>${escapeXmlText(title)}</a:t></a:r></a:p></p:txBody></p:sp>`;
  return `${head}${shape}${close}`;
}

/** 빈 슬라이드(선택: 제목 텍스트 상자) 하나를 만든다. */
export function addSlide(pkg: OoxmlPackage, options: AddSlideOptions = {}): SlidePackagingResult {
  const presentation = pkg.xml(PPTX_PRESENTATION_PART);
  const slideCount = readSlideIdList(presentation).entries.length;
  const position = options.position ?? slideCount + 1;
  if (position < 1 || position > slideCount + 1) {
    throw new Error(`슬라이드 위치 ${position}이 범위를 벗어났다(1~${slideCount + 1})`);
  }
  const layoutPartName = pickLayout(pkg, { ...options, position });
  const partName = nextPartName(pkg, 'ppt/slides', 'slide', 'xml');
  const relsPart = relsPartFor(partName);

  pkg.setPart(relsPart, textBytes(minimalRelationshipsXml()), RELS_CONTENT_TYPE);
  if (layoutPartName) {
    pkg.addRelationship(partName, {
      type: SLIDE_LAYOUT_REL_TYPE,
      target: relativeTarget(partName, layoutPartName),
    });
  }
  let slideXml = buildSlideXml(options.materializePlaceholders === true ? undefined : options.title);
  let placeholders: SlidePackagingResult['placeholders'] = [];
  if (options.materializePlaceholders === true && layoutPartName !== null) {
    const materialized = materializeLayoutPlaceholders(slideXml, pkg.xml(layoutPartName), {
      ...(options.title !== undefined ? { titleText: options.title } : {}),
      ...(options.includeUtilityPlaceholders !== undefined
        ? { includeUtility: options.includeUtilityPlaceholders }
        : {}),
    });
    slideXml = materialized.xml;
    placeholders = materialized.placeholders;
    // 제목 placeholder가 없으면 기존 동작(제목 텍스트 상자)으로 보완한다.
    if (options.title !== undefined && !placeholders.some((placeholder) => placeholder.hasTitleText)) {
      const appended = appendTextBox(slideXml, {
        text: options.title,
        x: 548640,
        y: 365760,
        cx: 8046720,
        cy: 548640,
        name: 'Title 1',
      });
      slideXml = appended.xml;
    }
  }
  pkg.setPart(partName, textBytes(slideXml), SLIDE_CONTENT_TYPE);

  const slideId = nextSlideIdNumber(presentation);
  const relationship = pkg.addRelationship(PPTX_PRESENTATION_PART, {
    type: SLIDE_REL_TYPE,
    target: relativeTarget(PPTX_PRESENTATION_PART, partName),
  });
  pkg.setXml(
    PPTX_PRESENTATION_PART,
    insertSlideId(pkg.xml(PPTX_PRESENTATION_PART), { id: slideId, relId: relationship.id }, position),
  );

  return {
    partName,
    slideId,
    relationshipId: relationship.id,
    layoutPartName,
    notesPartName: null,
    createdParts: [partName, relsPart],
    placeholders,
  };
}

export interface DuplicateSlideOptions {
  /** 복제본을 넣을 1부터의 위치. 없으면 원본 바로 뒤. */
  position?: number;
  /** `true`면 차트 파트를 공유한다(기본 false = 분리). */
  shareCharts?: boolean;
}

/** 슬라이드 하나를 복제한다(슬라이드·관계·노트 파트, 콘텐츠 타입, sldIdLst 항목). */
export function duplicateSlide(
  pkg: OoxmlPackage,
  sourcePart: string,
  options: DuplicateSlideOptions = {},
): SlidePackagingResult {
  const presentation = pkg.xml(PPTX_PRESENTATION_PART);
  const entries = readSlideIdList(presentation).entries;
  const sourceIndex = entries.findIndex((entry) => {
    const rel = pkg.relationshipsOf(PPTX_PRESENTATION_PART).find((candidate) => candidate.id === entry.relId);
    return rel ? resolveTarget(PPTX_PRESENTATION_PART, rel) === sourcePart : false;
  });
  if (sourceIndex < 0) throw new Error(`${sourcePart}는 프레젠테이션 슬라이드가 아니다`);
  const position = options.position ?? sourceIndex + 2;
  if (position < 1 || position > entries.length + 1) {
    throw new Error(`복제 위치 ${position}이 범위를 벗어났다(1~${entries.length + 1})`);
  }

  const partName = nextPartName(pkg, 'ppt/slides', 'slide', 'xml');
  const sourceRels = pkg.relationshipsOf(sourcePart);
  const notesRel = sourceRels.find((rel) => rel.type.endsWith('/notesSlide'));
  const notesSourcePart = notesRel ? resolveTarget(sourcePart, notesRel) : null;
  const createdParts: string[] = [partName];

  pkg.setPart(partName, pkg.parts.get(sourcePart)!, SLIDE_CONTENT_TYPE);

  let notesPartName: string | null = null;
  if (notesSourcePart && pkg.has(notesSourcePart)) {
    notesPartName = nextPartName(pkg, 'ppt/notesSlides', 'notesSlide', 'xml');
    pkg.setPart(notesPartName, pkg.parts.get(notesSourcePart)!, NOTES_SLIDE_CONTENT_TYPE);
    pkg.setPart(
      relsPartFor(notesPartName),
      textBytes(notesRelationshipsXml(pkg, partName, notesPartName)),
      RELS_CONTENT_TYPE,
    );
    createdParts.push(notesPartName, relsPartFor(notesPartName));
  }

  let relsXml = minimalRelationshipsXml();
  let layoutPartName: string | null = null;
  for (const rel of sourceRels) {
    if (rel.type.endsWith('/slideLayout')) layoutPartName = resolveTarget(sourcePart, rel);
    let target =
      notesRel && rel.id === notesRel.id && notesPartName ? relativeTarget(partName, notesPartName) : rel.target;
    // A302: 차트는 슬라이드별로 분리한다 — 복제본에서 시리즈를 고쳐도 원본에 전파되지 않는다.
    if (rel.type.endsWith('/chart') && options.shareCharts !== true) {
      const sourceChart = resolveTarget(sourcePart, rel);
      if (sourceChart && pkg.has(sourceChart)) {
        const cloned = cloneChartPart(pkg, sourceChart, partName);
        target = relativeTarget(partName, cloned.partName);
        createdParts.push(...cloned.createdParts);
      }
    }
    relsXml = addRelationshipToXml(relsXml, { ...rel, target });
  }
  pkg.setPart(relsPartFor(partName), textBytes(relsXml), RELS_CONTENT_TYPE);
  createdParts.push(relsPartFor(partName));

  const slideId = nextSlideIdNumber(presentation);
  const relationship = pkg.addRelationship(PPTX_PRESENTATION_PART, {
    type: SLIDE_REL_TYPE,
    target: relativeTarget(PPTX_PRESENTATION_PART, partName),
  });
  pkg.setXml(
    PPTX_PRESENTATION_PART,
    insertSlideId(pkg.xml(PPTX_PRESENTATION_PART), { id: slideId, relId: relationship.id }, position),
  );

  return {
    partName,
    slideId,
    relationshipId: relationship.id,
    layoutPartName,
    notesPartName,
    createdParts,
    placeholders: [],
  };
}

/**
 * 차트 파트와 그 의존 파트(임베디드 워크북·이미지)를 복제한다. 차트 XML은 그대로 두고,
 * 복제본 관계 파트의 Target만 새 파트 이름으로 바꾼다 — r:id 참조는 유지된다.
 */
function cloneChartPart(
  pkg: OoxmlPackage,
  sourceChartPart: string,
  ownerPart: string,
): { partName: string; createdParts: string[] } {
  void ownerPart;
  const chartPartName = nextPartName(pkg, 'ppt/charts', 'chart', 'xml');
  pkg.setPart(
    chartPartName,
    pkg.parts.get(sourceChartPart)!,
    pkg.contentTypeOf(sourceChartPart) ?? CHART_CONTENT_TYPE,
  );
  const createdParts: string[] = [chartPartName];
  const sourceRelsPart = relsPartFor(sourceChartPart);
  if (!pkg.has(sourceRelsPart)) return { partName: chartPartName, createdParts };

  let relsXml = pkg.xml(sourceRelsPart);
  const suffix = chartPartName.slice(chartPartName.lastIndexOf('/') + 1).replace(/\.xml$/, '');
  for (const rel of pkg.relationshipsOf(sourceChartPart)) {
    if (rel.targetMode === 'External') continue;
    if (!rel.type.endsWith('/package') && !rel.type.endsWith('/image')) continue;
    const target = resolveTarget(sourceChartPart, rel);
    if (!target || !pkg.has(target)) continue;
    const slash = target.lastIndexOf('/');
    const dir = target.slice(0, slash);
    const base = target.slice(slash + 1);
    const dot = base.lastIndexOf('.');
    const stem = dot > 0 ? base.slice(0, dot) : base;
    const extension = dot > 0 ? base.slice(dot + 1) : 'bin';
    const newTarget = `${dir}/${stem}_${suffix}.${extension}`;
    if (!pkg.has(newTarget)) {
      pkg.setPart(newTarget, pkg.parts.get(target)!, pkg.contentTypeOf(target) ?? undefined);
      createdParts.push(newTarget);
    }
    relsXml = rewriteRelationshipTarget(relsXml, rel.id, relativeTarget(chartPartName, newTarget));
  }
  pkg.setPart(relsPartFor(chartPartName), textBytes(relsXml), RELS_CONTENT_TYPE);
  createdParts.push(relsPartFor(chartPartName));
  return { partName: chartPartName, createdParts };
}

function rewriteRelationshipTarget(xml: string, id: string, target: string): string {
  const idPattern = new RegExp(`\\bId="${escapeRegExp(id)}"`);
  return xml.replace(/<Relationship\b[^>]*\/?>/g, (tag) => {
    if (!idPattern.test(tag)) return tag;
    return tag.replace(/\bTarget="[^"]*"/, `Target="${escapeXmlAttr(target)}"`);
  });
}

function notesRelationshipsXml(pkg: OoxmlPackage, slidePart: string, notesPart: string): string {
  let xml = minimalRelationshipsXml();
  const master = pkg.relatedTargets(PPTX_PRESENTATION_PART, 'notesMaster')[0];
  let index = 1;
  if (master) {
    xml = addRelationshipToXml(xml, {
      id: `rId${index++}`,
      type: NOTES_MASTER_REL_TYPE,
      target: relativeTarget(notesPart, master),
      targetMode: 'Internal',
    });
  }
  xml = addRelationshipToXml(xml, {
    id: `rId${index}`,
    type: SLIDE_REL_TYPE,
    target: relativeTarget(notesPart, slidePart),
    targetMode: 'Internal',
  });
  return xml;
}

export interface DeleteSlideResult {
  removedParts: string[];
  /** 삭제된 슬라이드가 참조했지만 다른 파트가 아직 쓰는 미디어/차트(유실 없음). */
  retainedMedia: string[];
}

/** 슬라이드와 그 노트 파트를 지운다. 미디어·차트 파트는 지우지 않는다(바이트 보존). */
export function deleteSlide(pkg: OoxmlPackage, slidePart: string): DeleteSlideResult {
  const rels = pkg.relationshipsOf(slidePart);
  const notesRel = rels.find((rel) => rel.type.endsWith('/notesSlide'));
  const notesPartName = notesRel ? resolveTarget(slidePart, notesRel) : null;
  const mediaParts = rels
    .filter((rel) => rel.type.endsWith('/image') || rel.type.endsWith('/chart') || rel.type.endsWith('/diagramData'))
    .map((rel) => resolveTarget(slidePart, rel))
    .filter((target): target is string => target !== null);

  const presentationRel = pkg
    .relationshipsOf(PPTX_PRESENTATION_PART)
    .find((rel) => rel.type.endsWith('/slide') && resolveTarget(PPTX_PRESENTATION_PART, rel) === slidePart);
  const removedParts: string[] = [];
  if (presentationRel) {
    pkg.setXml(
      PPTX_PRESENTATION_PART,
      removeSlideIdEntry(pkg.xml(PPTX_PRESENTATION_PART), presentationRel.id),
    );
    pkg.removeRelationship(PPTX_PRESENTATION_PART, presentationRel.id);
  }
  if (notesPartName && pkg.has(notesPartName)) {
    pkg.removePart(notesPartName);
    removedParts.push(notesPartName, relsPartFor(notesPartName));
  }
  pkg.removePart(slidePart);
  removedParts.push(slidePart, relsPartFor(slidePart));

  return { removedParts, retainedMedia: mediaParts.filter((part) => pkg.parts.has(part)) };
}

function removeSlideIdEntry(presentationXml: string, relId: string): string {
  const entry = readSlideIdList(presentationXml).entries.find((candidate) => candidate.relId === relId);
  if (!entry) return presentationXml;
  return presentationXml.slice(0, entry.start) + presentationXml.slice(entry.end);
}

/**
 * 노트 슬라이드 파트를 확보한다. 없으면 만든다(노트마스터 관계가 필요).
 * 반환값은 노트 파트 이름.
 */
export function ensureNotesSlide(pkg: OoxmlPackage, slidePart: string): string {
  const existing = pkg.relationshipsOf(slidePart).find((rel) => rel.type.endsWith('/notesSlide'));
  if (existing) {
    const target = resolveTarget(slidePart, existing);
    if (target && pkg.has(target)) return target;
  }
  const master = pkg.relatedTargets(PPTX_PRESENTATION_PART, 'notesMaster')[0];
  if (!master) {
    throw new Error('노트마스터가 없어 노트 슬라이드를 만들 수 없다');
  }
  const notesPartName = nextPartName(pkg, 'ppt/notesSlides', 'notesSlide', 'xml');
  pkg.setPart(notesPartName, textBytes(buildNotesSlideXml([''])), NOTES_SLIDE_CONTENT_TYPE);
  pkg.setPart(
    relsPartFor(notesPartName),
    textBytes(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="${NOTES_MASTER_REL_TYPE}" Target="${relativeTarget(notesPartName, master)}"/>` +
        `<Relationship Id="rId2" Type="${SLIDE_REL_TYPE}" Target="${relativeTarget(notesPartName, slidePart)}"/>` +
        `</Relationships>`,
    ),
    RELS_CONTENT_TYPE,
  );
  pkg.addRelationship(slidePart, { type: NOTES_SLIDE_REL_TYPE, target: relativeTarget(slidePart, notesPartName) });
  return notesPartName;
}

/** 슬라이드 XML에 텍스트 상자를 추가한다. */
export function appendTextBox(
  slideXml: string,
  options: { text: string; x: number; y: number; cx: number; cy: number; rotation?: number; name?: string },
): { xml: string; shapeId: string } {
  const shapeId = nextShapeId(slideXml);
  const rot =
    options.rotation === undefined || options.rotation === 0 ? '' : ` rot="${Math.round(options.rotation * 60000)}"`;
  const shape =
    `<p:sp><p:nvSpPr><p:cNvPr id="${shapeId}" name="${escapeXmlAttr(options.name ?? `TextBox ${shapeId}`)}"/>` +
    `<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${rot}><a:off x="${options.x}" y="${options.y}"/>` +
    `<a:ext cx="${options.cx}" cy="${options.cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody><a:bodyPr wrap="square"><a:spAutoFit/></a:bodyPr><a:lstStyle/>` +
    `<a:p><a:r><a:t>${escapeXmlText(options.text)}</a:t></a:r></a:p></p:txBody></p:sp>`;
  return { xml: appendToSpTree(slideXml, shape), shapeId };
}

/** 노트 본문 텍스트 설정. 본문 placeholder가 없으면 원문 그대로 돌려준다. */
export function setNotesText(notesXml: string, notesPartName: string, paragraphs: readonly string[]): string {
  const body = scanPptxShapes(notesXml, notesPartName).find((shape) => shape.placeholderType === 'body');
  if (!body) return notesXml;
  return setShapeText(notesXml, body, paragraphs);
}
