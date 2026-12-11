/**
 * 관계(Relationship) 해석 — OPC의 유일한 정본 그래프.
 *
 * 파일명 규칙으로 파트를 추측하지 않는다. 실제로 `notesSlide2.xml`이 3번 슬라이드의
 * 노트인 경우가 흔하다(WO-0000A A003 실측). 문서 구조는 관계 그래프로만 푼다.
 */

import type { RelationshipView } from '@pkpilot0026/contracts';

import { partText } from './zip.js';

export interface Relationship extends RelationshipView {}

export const RELS_CONTENT_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';

/** 원본 파트의 관계 파트 이름. `''`(패키지 루트)는 `_rels/.rels`. */
export function relsPartFor(sourcePart: string): string {
  if (sourcePart === '') return '_rels/.rels';
  const slash = sourcePart.lastIndexOf('/');
  const dir = slash >= 0 ? sourcePart.slice(0, slash + 1) : '';
  const base = sourcePart.slice(slash + 1);
  return `${dir}_rels/${base}.rels`;
}

/** 관계 파트 이름이 가리키는 원본 파트. */
export function sourcePartForRels(relsPart: string): string {
  if (relsPart === '_rels/.rels') return '';
  const index = relsPart.lastIndexOf('_rels/');
  const dir = relsPart.slice(0, index);
  const base = relsPart.slice(index + 6).replace(/\.rels$/, '');
  return `${dir}${base}`;
}

/** 관계 Target을 패키지 파트 이름으로 해석한다. External이면 `null`. */
export function resolveTarget(sourcePart: string, rel: RelationshipView): string | null {
  if (rel.targetMode === 'External') return null;
  const target = rel.target;
  const baseDir = sourcePart === '' ? '' : sourcePart.slice(0, sourcePart.lastIndexOf('/') + 1);
  const combined = target.startsWith('/') ? target.slice(1) : `${baseDir}${target}`;
  const stack: string[] = [];
  for (const segment of combined.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') stack.pop();
    else stack.push(segment);
  }
  return stack.join('/');
}

export function readRelationships(parts: Map<string, Uint8Array>, relsPart: string): Relationship[] {
  const data = parts.get(relsPart);
  if (!data) return [];
  const xml = partText(data);
  const out: Relationship[] = [];
  for (const tag of xml.matchAll(/<Relationship\b[^>]*\/?>/g)) {
    const raw = tag[0];
    const attr = (name: string) => new RegExp(`${name}="([^"]*)"`).exec(raw)?.[1];
    const id = attr('Id');
    const type = attr('Type');
    const target = attr('Target');
    if (!id || !type || target === undefined) continue;
    out.push({
      id,
      type,
      target: target.replace(/&amp;/g, '&'),
      targetMode: (attr('TargetMode') as 'External' | undefined) ?? 'Internal',
    });
  }
  return out;
}

export function readAllRelationships(parts: Map<string, Uint8Array>): Map<string, Relationship[]> {
  const map = new Map<string, Relationship[]>();
  for (const name of parts.keys()) {
    if (name.endsWith('.rels') && name.includes('_rels/')) {
      const rels = readRelationships(parts, name);
      if (rels.length) map.set(sourcePartForRels(name), rels);
    }
  }
  return map;
}

/** 관계 타입의 마지막 조각(`…/slide` → `slide`). */
export function relationshipKind(type: string): string {
  const slash = type.lastIndexOf('/');
  return slash >= 0 ? type.slice(slash + 1) : type;
}

/* ------------------------------------------------------------------------- */
/* 쓰기 — 기존 Relationship 요소의 바이트를 가능한 한 그대로 유지한다         */
/* ------------------------------------------------------------------------- */

const RELATIONSHIPS_ROOT = /<Relationships\b[^>]*>/;

function escapeAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

/** 새 관계 요소를 직렬화한다. `Id`/`Type`/`Target` 순서를 고정해 결정론적으로 만든다. */
export function serializeRelationship(rel: Relationship): string {
  const targetMode = rel.targetMode === 'External' ? ' TargetMode="External"' : '';
  return `<Relationship Id="${escapeAttr(rel.id)}" Type="${escapeAttr(rel.type)}" Target="${escapeAttr(rel.target)}"${targetMode}/>`;
}

/**
 * 관계 파트 XML에 요소 하나를 추가한다. 기존 요소의 텍스트는 건드리지 않고
 * `</Relationships>` 바로 앞에만 삽입한다.
 */
export function addRelationshipXml(xml: string, rel: Relationship): string {
  if (new RegExp(`<Relationship\\b[^>]*Id="${escapeRegExp(rel.id)}"`).test(xml)) {
    throw new Error(`관계 Id ${rel.id}가 이미 있다`);
  }
  const closeAt = xml.lastIndexOf('</Relationships>');
  if (closeAt < 0) throw new Error('관계 파트에 Relationships 루트가 없다');
  return `${xml.slice(0, closeAt)}${serializeRelationship(rel)}${xml.slice(closeAt)}`;
}

/** 관계 파트 XML에서 요소 하나를 제거한다. 나머지는 바이트 그대로 남는다. */
export function removeRelationshipXml(xml: string, id: string): { xml: string; removed: boolean } {
  const pattern = new RegExp(`<Relationship\\b[^>]*Id="${escapeRegExp(id)}"[^>]*\\/>\\s*`, 'g');
  const next = xml.replace(pattern, '');
  return { xml: next, removed: next !== xml };
}

/** 관계 파트가 없을 때 쓰는 최소 뼈대. */
export function emptyRelationshipsXml(): string {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
}

/** 관계 파트의 루트 요소가 있는지. */
export function hasRelationshipsRoot(xml: string): boolean {
  return RELATIONSHIPS_ROOT.test(xml);
}

/** 관계 파트에서 다음에 쓸 `rIdN`을 고른다. */
export function nextRelationshipId(rels: readonly Relationship[]): string {
  let max = 0;
  for (const rel of rels) {
    const match = /^rId(\d+)$/.exec(rel.id);
    if (match) max = Math.max(max, Number(match[1]));
  }
  return `rId${max + 1}`;
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
