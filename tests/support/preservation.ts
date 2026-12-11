/**
 * WO-0004A — 보존 계측 하네스 (Pickle A).
 *
 * Gate A4의 수치(비대상 파트 바이트 동일률·관계 오류·자료 손실·이미지 손실·False Success)를
 * **한 곳에서** 계산한다. `tests/core/gate-a4.test.ts`가 임계값을 단언하고,
 * `docs/engineering-a/wo-0004/tools/preservation-metrics.ts`가 같은 함수로 증빙 JSON을 쓴다.
 *
 * 계측은 엔진의 자기 보고를 믿지 않는다:
 *  - 변경 파트는 **원본과 산출물의 파트 해시**로 직접 비교한다.
 *  - 대상 파트는 엔진 응답이 아니라 **편집한 런이 들어 있던 파트**에서 독립적으로 정한다.
 *  - 재열기는 산출물을 새 세션으로 열어 슬라이드/문단 수와 검증 상태를 다시 본다.
 */
import { readFileSync, readdirSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';

import { buildManifest, unzipMap } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';
import { DocxDocument } from '@pkpilot0026/docx';

export const REPO_ROOT = resolve(new URL('../..', import.meta.url).pathname);

export interface PartDiffSummary {
  total: number;
  unchanged: number;
  changed: string[];
  added: string[];
  removed: string[];
  /** 대상이 아닌데 바뀐 파트 — Gate A4에서는 0이어야 한다. */
  unrelatedChanged: string[];
  /** 비대상 파트 중 바이트가 같은 비율(0~1). */
  unrelatedByteIdentity: number;
}

export interface StructureCheck {
  ok: boolean;
  errors: string[];
  danglingRelationships: number;
  partsWithoutContentType: number;
  duplicateRelationshipIds: number;
  orphanOverrides: number;
  externalRelationships: number;
  macroParts: number;
  signatureParts: number;
  encrypted: boolean;
}

export interface NoopMeasurement {
  byteIdentical: boolean;
  sameLength: boolean;
  revisionUnchanged: boolean;
}

export interface EditMeasurement {
  functionId: string;
  /** 편집이 실제로 일어났는가(엔진 ok + 대상 텍스트 변화). */
  applied: boolean;
  /** 엔진이 거부해 건너뛴 후보 수(각주·필드 문단 등) — 거부는 무변경이어야 한다. */
  skippedTargets: number;
  targetParts: string[];
  reportedChangedParts: string[];
  diff: PartDiffSummary;
  reopened: boolean;
  /** 재열기 후 객체 수(슬라이드/문단)가 편집 전과 같은가. */
  objectCountBefore: number;
  objectCountAfter: number;
  revisionChanged: boolean;
  deterministicExport: boolean;
  structure: StructureCheck;
  media: { total: number; preserved: number };
  charts: { total: number; preserved: number };
  embeddings: { total: number; preserved: number };
  themes: { total: number; preserved: number };
  styles: { total: number; preserved: number };
  fonts: { total: number; preserved: number };
  /** 편집 전후 텍스트 총량(대상 제외 불가) — 급감(>10%)이면 손실로 본다. */
  textCharactersBefore: number;
  textCharactersAfter: number;
}

export interface PreservationMeasurement {
  file: string;
  format: 'pptx' | 'docx';
  bytes: number;
  parts: number;
  validationOk: boolean;
  noop: NoopMeasurement;
  edit: EditMeasurement | null;
  failures: string[];
}

const MEDIA = /^(?:ppt|word)\/media\//i;
const CHARTS = /^ppt\/charts\/[^/]+\.xml$/i;
const EMBEDDINGS = /^(?:ppt|word)\/embeddings\//i;
const THEMES = /^(?:ppt|word)\/theme\/[^/]+\.xml$/i;
const STYLES = /^word\/styles(?:WithEffects)?\.xml$/i;
const FONTS = /^(?:ppt|word)\/fontTable\.xml$/i;

function partHashes(bytes: Uint8Array): Map<string, string> {
  const manifest = buildManifest(unzipMap(bytes));
  const out = new Map<string, string>();
  for (const record of manifest) out.set(record.partName, record.sha256);
  return out;
}

export function diffParts(
  before: Map<string, string>,
  after: Map<string, string>,
  targetParts: readonly string[],
): PartDiffSummary {
  const changed: string[] = [];
  const added: string[] = [];
  const removed: string[] = [];
  let unchanged = 0;
  for (const [name, hash] of before) {
    if (!after.has(name)) {
      removed.push(name);
      continue;
    }
    if (after.get(name) === hash) unchanged++;
    else changed.push(name);
  }
  for (const name of after.keys()) if (!before.has(name)) added.push(name);

  const target = new Set(targetParts);
  const unrelatedChanged = [...changed, ...removed].filter((name) => !target.has(name)).sort();
  const unrelatedTotal = before.size - [...before.keys()].filter((name) => target.has(name)).length;
  const unrelatedUnchanged = unchanged - [...before.keys()].filter((name) => target.has(name) && after.has(name) && after.get(name) === before.get(name)).length;
  return {
    total: before.size,
    unchanged,
    changed: changed.sort(),
    added: added.sort(),
    removed: removed.sort(),
    unrelatedChanged,
    unrelatedByteIdentity: unrelatedTotal <= 0 ? 1 : unrelatedUnchanged / unrelatedTotal,
  };
}

function structureOf(validation: {
  ok: boolean;
  errors: string[];
  stats: {
    danglingRelationships: string[];
    partsWithoutContentType: string[];
    duplicateRelationshipIds: string[];
    orphanOverrides: string[];
    externalRelationships: number;
    macroParts: string[];
    signatureParts?: string[];
    encrypted: boolean;
  };
}): StructureCheck {
  return {
    ok: validation.ok,
    errors: validation.errors,
    danglingRelationships: validation.stats.danglingRelationships.length,
    partsWithoutContentType: validation.stats.partsWithoutContentType.length,
    duplicateRelationshipIds: validation.stats.duplicateRelationshipIds.length,
    orphanOverrides: validation.stats.orphanOverrides.length,
    externalRelationships: validation.stats.externalRelationships,
    macroParts: validation.stats.macroParts.length,
    signatureParts: validation.stats.signatureParts?.length ?? 0,
    encrypted: validation.stats.encrypted,
  };
}

function groupPreserved(
  before: Map<string, string>,
  after: Map<string, string>,
  pattern: RegExp,
): { total: number; preserved: number } {
  const names = [...before.keys()].filter((name) => pattern.test(name));
  const preserved = names.filter((name) => after.get(name) === before.get(name)).length;
  return { total: names.length, preserved };
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index++) if (a[index] !== b[index]) return false;
  return true;
}

export async function measurePptx(path: string): Promise<PreservationMeasurement> {
  const file = basename(path);
  const bytes = new Uint8Array(readFileSync(path));
  const failures: string[] = [];
  const doc = PptxDocument.open(bytes);
  const inventory = doc.inspect();
  const before = partHashes(bytes);
  const objectCountBefore = inventory.objects.length;
  const textBefore = doc
    .findRuns('', { exact: false })
    .reduce((sum, run) => sum + run.text.length, 0);

  const noopExport = await doc.export();
  const noop: NoopMeasurement = {
    byteIdentical: sameBytes(bytes, noopExport),
    sameLength: bytes.length === noopExport.length,
    revisionUnchanged: doc.revision.revision === inventory.revision.revision,
  };
  if (!noop.byteIdentical) failures.push('no-op export가 원본 바이트와 다르다');

  const candidates = doc.findRuns('', { exact: false }).filter((run) => run.text.trim().length >= 3);
  const target = candidates[0];
  if (!target) {
    return {
      file,
      format: 'pptx',
      bytes: bytes.length,
      parts: before.size,
      validationOk: inventory.validation.ok,
      noop,
      edit: null,
      failures: [...failures, '편집 가능한 텍스트 런이 없다'],
    };
  }

  const result = doc.setText({
    slideIndex: target.slideIndex,
    shapeId: target.shapeId,
    paragraphIndex: target.paragraphIndex,
    runIndex: target.runIndex,
    text: `WO-0004A 보존 검증 ${target.slideIndex}`,
    expectedText: target.text,
  });
  const applied = result.ok;
  if (!applied) failures.push(`텍스트 편집 실패: ${result.error?.code ?? 'unknown'}`);

  const edited = await doc.export();
  const after = partHashes(edited);
  const targetParts = [target.partName];
  const diff = diffParts(before, after, targetParts);
  if (diff.unrelatedChanged.length > 0) failures.push(`비대상 파트 변경: ${diff.unrelatedChanged.join(',')}`);
  if (diff.added.length > 0) failures.push(`편집이 파트를 추가했다: ${diff.added.join(',')}`);
  if (diff.removed.length > 0) failures.push(`편집이 파트를 삭제했다: ${diff.removed.join(',')}`);

  const reopened = PptxDocument.open(edited);
  const objectCountAfter = reopened.inspect().objects.length;
  if (objectCountAfter !== objectCountBefore) {
    failures.push(`재열기 객체 수 변화: ${objectCountBefore} → ${objectCountAfter}`);
  }
  const textAfter = reopened
    .findRuns('', { exact: false })
    .reduce((sum, run) => sum + run.text.length, 0);

  const structure = structureOf(reopened.inspect().validation);
  if (!structure.ok) failures.push(`재열기 구조 검증 실패: ${structure.errors.join('; ')}`);
  if (structure.danglingRelationships > 0) failures.push('dangling 관계가 생겼다');
  if (structure.partsWithoutContentType > 0) failures.push('콘텐츠 타입 없는 파트가 생겼다');
  if (structure.duplicateRelationshipIds > 0) failures.push('관계 Id 중복이 생겼다');

  const again = await reopened.export();
  const deterministicExport = sameBytes(edited, again);
  if (!deterministicExport) failures.push('같은 세션의 재내보내기가 결정론적이지 않다');

  const revisionChanged = result.meta.revisionBefore !== result.meta.revisionAfter;
  if (applied && !revisionChanged) failures.push('성공한 편집이 리비전을 바꾸지 않았다');

  return {
    file,
    format: 'pptx',
    bytes: bytes.length,
    parts: before.size,
    validationOk: inventory.validation.ok,
    noop,
    edit: {
      functionId: 'pptx.text.set',
      applied,
      skippedTargets: 0,
      targetParts,
      reportedChangedParts: [...(result.meta.changedParts ?? [])],
      diff,
      reopened: objectCountAfter > 0,
      objectCountBefore,
      objectCountAfter,
      revisionChanged,
      deterministicExport,
      structure,
      media: groupPreserved(before, after, MEDIA),
      charts: groupPreserved(before, after, CHARTS),
      embeddings: groupPreserved(before, after, EMBEDDINGS),
      themes: groupPreserved(before, after, THEMES),
      styles: groupPreserved(before, after, STYLES),
      fonts: groupPreserved(before, after, FONTS),
      textCharactersBefore: textBefore,
      textCharactersAfter: textAfter,
    },
    failures,
  };
}

export async function measureDocx(path: string): Promise<PreservationMeasurement> {
  const file = basename(path);
  const bytes = new Uint8Array(readFileSync(path));
  const failures: string[] = [];
  const doc = DocxDocument.open(bytes);
  const inventory = doc.inspect();
  const before = partHashes(bytes);
  const objectCountBefore = inventory.objects.length;
  const textBefore = doc.paragraphs().reduce((sum, paragraph) => sum + paragraph.text.length, 0);

  const noopExport = await doc.export();
  const noop: NoopMeasurement = {
    byteIdentical: sameBytes(bytes, noopExport),
    sameLength: bytes.length === noopExport.length,
    revisionUnchanged: doc.revision.revision === inventory.revision.revision,
  };
  if (!noop.byteIdentical) failures.push('no-op export가 원본 바이트와 다르다');

  const candidates = doc.paragraphs().filter((paragraph) => paragraph.text.trim().length >= 3);
  let skippedTargets = 0;
  let firstFailure: string | null = null;
  let result: ReturnType<DocxDocument['setParagraphText']> | null = null;
  for (const candidate of candidates) {
    const attempt = doc.setParagraphText({
      index: candidate.index,
      text: `WO-0004A 보존 검증 ${candidate.index}`,
    });
    if (attempt.ok) {
      result = attempt;
      break;
    }
    skippedTargets += 1;
    firstFailure ??= attempt.error?.code ?? 'unknown';
    if (skippedTargets >= 5) break;
  }
  if (!result) {
    return {
      file,
      format: 'docx',
      bytes: bytes.length,
      parts: before.size,
      validationOk: inventory.validation.ok,
      noop,
      edit: null,
      failures: [...failures, `편집 가능한 문단이 없다(${firstFailure ?? 'none'})`],
    };
  }

  const applied = result.ok;
  if (!applied) failures.push(`문단 편집 실패: ${result.error?.code ?? 'unknown'}`);

  const edited = await doc.export();
  const after = partHashes(edited);
  const targetParts = [doc.bodyPartName];
  const diff = diffParts(before, after, targetParts);
  if (diff.unrelatedChanged.length > 0) failures.push(`비대상 파트 변경: ${diff.unrelatedChanged.join(',')}`);
  if (diff.removed.length > 0) failures.push(`편집이 파트를 삭제했다: ${diff.removed.join(',')}`);

  const reopened = DocxDocument.open(edited);
  const objectCountAfter = reopened.inspect().objects.length;
  if (objectCountAfter !== objectCountBefore) {
    failures.push(`재열기 객체 수 변화: ${objectCountBefore} → ${objectCountAfter}`);
  }
  const textAfter = reopened.paragraphs().reduce((sum, paragraph) => sum + paragraph.text.length, 0);

  const structure = structureOf(reopened.inspect().validation);
  if (!structure.ok) failures.push(`재열기 구조 검증 실패: ${structure.errors.join('; ')}`);
  if (structure.danglingRelationships > 0) failures.push('dangling 관계가 생겼다');
  if (structure.partsWithoutContentType > 0) failures.push('콘텐츠 타입 없는 파트가 생겼다');

  const again = await reopened.export();
  const deterministicExport = sameBytes(edited, again);
  if (!deterministicExport) failures.push('같은 세션의 재내보내기가 결정론적이지 않다');

  const revisionChanged = result.meta.revisionBefore !== result.meta.revisionAfter;
  if (applied && !revisionChanged) failures.push('성공한 편집이 리비전을 바꾸지 않았다');

  return {
    file,
    format: 'docx',
    bytes: bytes.length,
    parts: before.size,
    validationOk: inventory.validation.ok,
    noop,
    edit: {
      functionId: 'docx.paragraph.setText',
      applied,
      skippedTargets,
      targetParts,
      reportedChangedParts: [...(result.meta.changedParts ?? [])],
      diff,
      reopened: objectCountAfter > 0,
      objectCountBefore,
      objectCountAfter,
      revisionChanged,
      deterministicExport,
      structure,
      media: groupPreserved(before, after, MEDIA),
      charts: groupPreserved(before, after, CHARTS),
      embeddings: groupPreserved(before, after, EMBEDDINGS),
      themes: groupPreserved(before, after, THEMES),
      styles: groupPreserved(before, after, STYLES),
      fonts: groupPreserved(before, after, FONTS),
      textCharactersBefore: textBefore,
      textCharactersAfter: textAfter,
    },
    failures,
  };
}

export function goldenPptx(): string[] {
  return readdirSync(join(REPO_ROOT, 'fixtures/pptx/golden'))
    .filter((name) => name.endsWith('.pptx'))
    .sort()
    .map((name) => join(REPO_ROOT, 'fixtures/pptx/golden', name));
}

export function goldenDocx(): string[] {
  return readdirSync(join(REPO_ROOT, 'fixtures/docx/golden'))
    .filter((name) => name.endsWith('.docx'))
    .sort()
    .map((name) => join(REPO_ROOT, 'fixtures/docx/golden', name));
}

/** 기존 Office 문서 계열(선행 워크오더 산출물) — 게이트에서 함께 계측한다. */
export function legacyPptx(): string[] {
  return ['complex-deck.pptx', 'base-deck.pptx'].map((name) => join(REPO_ROOT, 'fixtures/pptx', name));
}

export function legacyDocx(): string[] {
  return ['complex-report.docx', 'base-report.docx'].map((name) => join(REPO_ROOT, 'fixtures/docx', name));
}

export async function measureAll(): Promise<PreservationMeasurement[]> {
  const out: PreservationMeasurement[] = [];
  for (const path of [...legacyPptx(), ...goldenPptx()]) out.push(await measurePptx(path));
  for (const path of [...legacyDocx(), ...goldenDocx()]) out.push(await measureDocx(path));
  return out;
}
