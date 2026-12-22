/**
 * R1.2 Contract v1.2.0 — `xlsx.styles.compact` 회귀 테스트 (§6.2).
 *
 * 미사용 cellXfs 제거·전 시트 s 재매핑·count 갱신·dryRun(쓰기 없음)·No-op 원문 바이트 보존·
 * 범위 밖 s 인덱스 거부(문서 무변경)·재개방·재호출 멱등.
 *
 * M-1(Duet Audit 2026-12-22): `s` 속성이 없는 `<c>`는 암묵적으로 `cellXfs[0]`을 쓰므로
 * xf 0은 참조 여부와 관계없이 항상 유지한다. 아래 「유효 서식 동일성」 테스트가 정리 전후
 * 모든 `<c>`(s 없음 포함)·`customFormat="1"` 행·`<col>`의 유효 xf 원문을 비교한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';
import { strFromU8 } from 'fflate';

import { OoxmlPackage, unzipMap } from '@pkpilot0026/opc';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';

const read = (relative: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../${relative}`, import.meta.url))));

const DEMO = read('fixtures/xlsx/demo-workbook.xlsx');
const WORKSHEET_PATTERN = /^xl\/worksheets\/[^/]+\.xml$/;

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) if (a[i] !== b[i]) return false;
  return true;
}

function cellXfsOf(stylesXml: string): { count: number; xfs: string[] } {
  const open = /<cellXfs\b[^>]*>/.exec(stylesXml);
  if (!open) return { count: 0, xfs: [] };
  const innerStart = open.index + open[0].length;
  const closeAt = stylesXml.indexOf('</cellXfs>', innerStart);
  const inner = stylesXml.slice(innerStart, closeAt);
  const xfs = [...inner.matchAll(/<xf\b[^>]*\/>|<xf\b[^>]*>[\s\S]*?<\/xf>/g)].map((match) => match[0]);
  const count = Number(/\bcount="(\d+)"/.exec(open[0])?.[1] ?? NaN);
  return { count, xfs };
}

function cellXfsFromParts(parts: ReadonlyMap<string, Uint8Array>): { count: number; xfs: string[] } {
  const styles = parts.get('xl/styles.xml');
  if (!styles) return { count: 0, xfs: [] };
  return cellXfsOf(strFromU8(styles));
}

interface EffectiveStyleRef {
  kind: 'c' | 'row' | 'col';
  partName: string;
  address: string;
  explicit: boolean;
  s: number;
  xf: string;
}

/**
 * 모든 시트의 서식 참조와 그 **유효 xf 원문**을 문서 순으로 모은다.
 * - `<c>`: `s`가 있으면 `cellXfs[s]`, 없으면 `cellXfs[0]`(OOXML 암묵 기본 서식).
 * - `<row customFormat="1">`: `s`가 있으면 `cellXfs[s]`.
 * - `<col>`: `style`(또는 `s`)이 있으면 `cellXfs[...]`.
 */
function collectEffectiveStyles(parts: ReadonlyMap<string, Uint8Array>): EffectiveStyleRef[] {
  const { xfs } = cellXfsFromParts(parts);
  const xfAt = (index: number): string => xfs[index] ?? `<cellXfs[${index}] 없음>`;
  const out: EffectiveStyleRef[] = [];
  for (const partName of [...parts.keys()].sort()) {
    if (!WORKSHEET_PATTERN.test(partName)) continue;
    const bytes = parts.get(partName);
    if (!bytes) continue;
    const xml = strFromU8(bytes);
    for (const match of xml.matchAll(/<c\b[^>]*>/g)) {
      const tag = match[0];
      const sMatch = /\bs="(-?\d+)"/.exec(tag);
      const explicit = sMatch !== null;
      const index = explicit ? Number(sMatch[1]) : 0;
      out.push({
        kind: 'c',
        partName,
        address: /\br="([^"]+)"/.exec(tag)?.[1] ?? `(r 없음 #${out.length})`,
        explicit,
        s: index,
        xf: xfAt(index),
      });
    }
    for (const match of xml.matchAll(/<row\b[^>]*>/g)) {
      const tag = match[0];
      if (!/\bcustomFormat="(?:1|true)"/.test(tag)) continue;
      const sMatch = /\bs="(-?\d+)"/.exec(tag);
      if (!sMatch) continue;
      const index = Number(sMatch[1]);
      out.push({
        kind: 'row',
        partName,
        address: `row ${/\br="(\d+)"/.exec(tag)?.[1] ?? '?'}`,
        explicit: true,
        s: index,
        xf: xfAt(index),
      });
    }
    for (const match of xml.matchAll(/<col\b[^>]*>/g)) {
      const tag = match[0];
      const sMatch = /\bstyle="(-?\d+)"/.exec(tag) ?? /\bs="(-?\d+)"/.exec(tag);
      if (!sMatch) continue;
      const index = Number(sMatch[1]);
      out.push({
        kind: 'col',
        partName,
        address: `col ${/\bmin="(\d+)"/.exec(tag)?.[1] ?? '?'}:${/\bmax="(\d+)"/.exec(tag)?.[1] ?? '?'}`,
        explicit: true,
        s: index,
        xf: xfAt(index),
      });
    }
  }
  return out;
}

/** 정리 전후 모든 `<c>`(s 없음 포함)·`customFormat="1"` 행·`<col>`의 유효 xf 원문이 같음을 단언한다. */
function expectEffectiveStylesUnchanged(
  beforeParts: ReadonlyMap<string, Uint8Array>,
  afterParts: ReadonlyMap<string, Uint8Array>,
): { cells: number; rows: number; cols: number; total: number } {
  const before = collectEffectiveStyles(beforeParts);
  const after = collectEffectiveStyles(afterParts);
  expect(after.map((r) => `${r.partName}|${r.kind}|${r.address}|${r.explicit}`)).toEqual(
    before.map((r) => `${r.partName}|${r.kind}|${r.address}|${r.explicit}`),
  );
  for (let i = 0; i < before.length; i += 1) {
    const b = before[i]!;
    const a = after[i]!;
    expect(
      a.xf,
      `${b.partName}!${b.address} (${b.kind}, sBefore=${b.s}, sAfter=${a.s}) 유효 xf가 정리 전후 다르다`,
    ).toBe(b.xf);
  }
  return {
    cells: before.filter((r) => r.kind === 'c').length,
    rows: before.filter((r) => r.kind === 'row').length,
    cols: before.filter((r) => r.kind === 'col').length,
    total: before.length,
  };
}

function patchedDemo(mutate: (pkg: OoxmlPackage) => void): Uint8Array {
  const pkg = OoxmlPackage.open(DEMO, { validate: false });
  mutate(pkg);
  return pkg.save();
}

function sheetParts(): string[] {
  return [...unzipMap(DEMO).keys()].filter((name) => WORKSHEET_PATTERN.test(name)).sort();
}

/**
 * DEMO에서 시트2 G2:G6의 `s="5"` 참조를 떼어 xf 5를 미참조로 만든다.
 * xf 0은 여전히 `s` 없는 셀 56개의 암묵 기본 서식이므로 유지돼야 한다.
 */
function demoWithUnreferencedXf(): Uint8Array {
  return patchedDemo((pkg) => {
    const part = 'xl/worksheets/sheet2.xml';
    const before = pkg.xml(part);
    const next = before.replace(/<c\b[^>]*>/g, (tag) => tag.replace(/\s+s="5"/g, ''));
    expect(next).not.toBe(before);
    pkg.setXml(part, next);
  });
}

/** 모든 시트의 `<c>`에서 `s` 속성을 지운다(셀은 전부 암묵적 xf 0만 사용). */
function stripCellStyleRefs(pkg: OoxmlPackage): void {
  for (const part of sheetParts()) {
    const before = pkg.xml(part);
    pkg.setXml(part, before.replace(/<c\b[^>]*>/g, (tag) => tag.replace(/\s+s="[^"]*"/g, '')));
  }
}

describe('R1.2 xlsx.styles.compact — 미사용 cellXfs 정리', () => {
  it('dryRun은 계산만 하고 파트·리비전을 바꾸지 않는다', async () => {
    const doc = XlsxDocument.open(demoWithUnreferencedXf());
    const before = await doc.export();
    const result = await doc.execute({ functionId: 'xlsx.styles.compact', request: { dryRun: true } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;
    expect(value.removed).toBeGreaterThan(0);
    expect(value.after).toBe(value.before - value.removed);
    expect(value.kept).toBe(value.after);
    expect(value.remappedCells).toBeGreaterThan(0);
    expect(value.remappedParts.length).toBeGreaterThan(0);
    expect(value.changedParts).toEqual([]);
    expect(result.meta.changedParts).toEqual([]);
    expect(result.meta.revisionBefore).toBe(result.meta.revisionAfter);
    expect(sameBytes(before, await doc.export())).toBe(true);
  });

  it('미참조 xf만 제거하고 전 시트 s를 재매핑하며 changedParts를 정확히 보고한다', async () => {
    const doc = XlsxDocument.open(demoWithUnreferencedXf());
    const beforeParts = unzipMap(await doc.export());
    const beforeStyles = strFromU8(beforeParts.get('xl/styles.xml')!);
    const beforeXfs = cellXfsOf(beforeStyles);
    const dry = await doc.execute({ functionId: 'xlsx.styles.compact', request: { dryRun: true } });
    expect(dry.ok).toBe(true);
    if (!dry.ok) return;
    const dryValue = dry.value as any;

    const result = await doc.execute({ functionId: 'xlsx.styles.compact', request: {} });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;
    expect(value.before).toBe(beforeXfs.xfs.length);
    expect(value.removed).toBeGreaterThan(0);
    expect(value.after).toBe(value.before - value.removed);
    // xf 0은 참조 여부와 관계없이 항상 유지된다(새 인덱스 0).
    expect(value.kept).toBeGreaterThanOrEqual(1);
    expect(value.removed).toBe(dryValue.removed);
    expect(value.after).toBe(dryValue.after);
    expect(value.kept).toBe(dryValue.kept);
    expect(value.remappedCells).toBe(dryValue.remappedCells);
    expect(value.remappedParts).toEqual(dryValue.remappedParts);
    expect(value.changedParts).toEqual(['xl/styles.xml', ...value.remappedParts].sort((a: string, b: string) => (a === 'xl/styles.xml' ? -1 : b === 'xl/styles.xml' ? 1 : a < b ? -1 : 1)));
    expect([...result.meta.changedParts].sort()).toEqual([...value.changedParts].sort());

    const afterDoc = await doc.export();
    const afterParts = unzipMap(afterDoc);
    const afterStyles = strFromU8(afterParts.get('xl/styles.xml')!);
    const afterXfs = cellXfsOf(afterStyles);
    expect(afterXfs.count).toBe(value.after);
    expect(afterXfs.xfs).toHaveLength(value.after);
    // xf 0(기본 서식)은 새 cellXfs의 인덱스 0에 원문 그대로 남는다.
    expect(afterXfs.xfs[0]).toBe(beforeXfs.xfs[0]);
    // 보존된 xf는 원문 그대로이고 제거된 xf만 사라졌다.
    for (const xf of afterXfs.xfs) expect(beforeXfs.xfs).toContain(xf);
    // 재매핑 뒤에도 모든 셀·행·열의 유효 서식이 같다.
    expectEffectiveStylesUnchanged(beforeParts, afterParts);
    // 비대상 파트(예: sharedStrings·workbook·docProps)는 바이트 그대로다.
    for (const [name, data] of beforeParts) {
      if (name === 'xl/styles.xml' || value.remappedParts.includes(name)) continue;
      const after = afterParts.get(name);
      expect(after, name).toBeDefined();
      expect(sameBytes(data, after!), name).toBe(true);
    }
    // 재매핑된 시트의 모든 s는 새 cellXfs 범위 안이다.
    for (const partName of value.remappedParts) {
      const xml = strFromU8(afterParts.get(partName)!);
      for (const match of xml.matchAll(/<c\b[^>]*\bs="(\d+)"[^>]*>/g)) {
        expect(Number(match[1])).toBeLessThan(value.after);
      }
    }
    const reopened = XlsxDocument.open(afterDoc);
    expect(reopened.validate().ok).toBe(true);
    // 두 번째 호출은 No-op(원문 바이트·리비전 불변).
    const second = await reopened.execute({ functionId: 'xlsx.styles.compact', request: {} });
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    expect((second.value as any).removed).toBe(0);
    expect((second.value as any).changedParts).toEqual([]);
    expect(second.meta.changedParts).toEqual([]);
    expect(second.meta.revisionBefore).toBe(second.meta.revisionAfter);
  });

  it('유효 서식 동일성: DEMO 정리 전후 모든 <c>·행·열의 유효 xf 원문이 같다 (xf 0 항상 유지 → No-op)', async () => {
    const doc = XlsxDocument.open(DEMO);
    const original = await doc.export();
    const beforeParts = unzipMap(original);
    const beforeRefs = collectEffectiveStyles(beforeParts);
    const beforeXfs = cellXfsFromParts(beforeParts);
    expect(beforeXfs.xfs).toHaveLength(11);
    const implicit = beforeRefs.filter((r) => r.kind === 'c' && !r.explicit);
    // 픽스처 조건: s="0" 없음, s 없는 <c> 56개(시트별 6·5·30·15) — M-1 재현 조건.
    expect(implicit).toHaveLength(56);
    expect(implicit.every((r) => r.s === 0)).toBe(true);
    expect(beforeRefs.filter((r) => r.kind === 'c' && r.explicit && r.s === 0)).toHaveLength(0);

    const result = await doc.execute({ functionId: 'xlsx.styles.compact', request: {} });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;

    const afterOriginal = await doc.export();
    const afterParts = unzipMap(afterOriginal);
    // s 없는 56셀을 포함한 모든 셀의 유효 xf가 정리 전후 같아야 한다.
    const stats = expectEffectiveStylesUnchanged(beforeParts, afterParts);
    expect(stats.total).toBe(beforeRefs.length);
    expect(stats.cells).toBe(124);

    // xf 0은 s 없는 셀 56개의 암묵 기본 서식이므로 "참조됨"이다.
    // DEMO는 xf 1..10을 모두 명시 참조하므로 미참조 xf가 없다 → No-op.
    expect(value.before).toBe(11);
    expect(value.after).toBe(11);
    expect(value.removed).toBe(0);
    expect(value.kept).toBe(11);
    expect(value.remappedCells).toBe(0);
    expect(value.changedParts).toEqual([]);
    expect(result.meta.changedParts).toEqual([]);
    expect(result.meta.revisionBefore).toBe(result.meta.revisionAfter);
    expect(sameBytes(original, afterOriginal)).toBe(true);
    expect(cellXfsFromParts(afterParts).xfs[0]).toBe(beforeXfs.xfs[0]);
  });

  it('추가 ①: xf 0만 쓰는 문서(모든 셀 s 없음) → xf 0만 남기고 미참조 xf 여러 개를 제거한다', async () => {
    const doc = XlsxDocument.open(patchedDemo((pkg) => stripCellStyleRefs(pkg)));
    const beforeParts = unzipMap(await doc.export());
    const beforeXfs = cellXfsFromParts(beforeParts);
    expect(beforeXfs.xfs).toHaveLength(11);
    const noS = collectEffectiveStyles(beforeParts).filter((r) => r.kind === 'c');
    expect(noS.length).toBeGreaterThan(0);
    expect(noS.every((r) => !r.explicit && r.s === 0)).toBe(true);

    const result = await doc.execute({ functionId: 'xlsx.styles.compact', request: {} });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;

    const afterBytes = await doc.export();
    const afterParts = unzipMap(afterBytes);
    // 셀 표시가 불변: 모든 셀이 원래 cellXfs[0]과 같은 xf를 쓴다.
    const stats = expectEffectiveStylesUnchanged(beforeParts, afterParts);
    expect(stats.cells).toBe(noS.length);

    const afterXfs = cellXfsFromParts(afterParts);
    expect(afterXfs.xfs).toEqual([beforeXfs.xfs[0]]);
    expect(afterXfs.count).toBe(1);
    expect(value.before).toBe(11);
    expect(value.after).toBe(1);
    expect(value.removed).toBe(10);
    expect(value.kept).toBe(1);
    expect(value.remappedCells).toBe(0);

    const reopened = XlsxDocument.open(afterBytes);
    expect(reopened.validate().ok).toBe(true);
    // 두 번째 호출은 No-op(원문 바이트·리비전 불변).
    const second = await reopened.execute({ functionId: 'xlsx.styles.compact', request: {} });
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    expect((second.value as any).removed).toBe(0);
    expect((second.value as any).changedParts).toEqual([]);
    expect(second.meta.revisionBefore).toBe(second.meta.revisionAfter);
    expect(sameBytes(afterBytes, await reopened.export())).toBe(true);
  });

  it('추가 ②: s="0" 명시 셀과 s 없는 셀이 섞인 문서 → 정리 후 둘 다 같은 xf다', async () => {
    const doc = XlsxDocument.open(
      patchedDemo((pkg) => {
        stripCellStyleRefs(pkg);
        const part = 'xl/worksheets/sheet1.xml';
        const before = pkg.xml(part);
        const next = before.replace(
          /<c\b([^>]*?)(\/?)>/,
          (_match, attrs: string, selfClose: string) => `<c${attrs} s="0"${selfClose}>`,
        );
        expect(next).not.toBe(before);
        pkg.setXml(part, next);
      }),
    );
    const beforeParts = unzipMap(await doc.export());
    const beforeXfs = cellXfsFromParts(beforeParts);
    const beforeRefs = collectEffectiveStyles(beforeParts);
    const explicitZero = beforeRefs.filter((r) => r.kind === 'c' && r.explicit);
    expect(explicitZero).toHaveLength(1);
    expect(explicitZero[0]!.s).toBe(0);
    expect(beforeRefs.filter((r) => r.kind === 'c' && !r.explicit).length).toBeGreaterThan(0);

    const result = await doc.execute({ functionId: 'xlsx.styles.compact', request: {} });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;

    const afterBytes = await doc.export();
    const afterParts = unzipMap(afterBytes);
    expectEffectiveStylesUnchanged(beforeParts, afterParts);

    const afterXfs = cellXfsFromParts(afterParts);
    expect(afterXfs.xfs).toHaveLength(1);
    expect(afterXfs.xfs[0]).toBe(beforeXfs.xfs[0]);
    expect(value.before).toBe(11);
    expect(value.after).toBe(1);
    expect(value.removed).toBe(10);
    expect(value.kept).toBe(1);

    const afterRefs = collectEffectiveStyles(afterParts);
    const afterExplicitZero = afterRefs.filter((r) => r.kind === 'c' && r.explicit);
    expect(afterExplicitZero).toHaveLength(1);
    expect(afterExplicitZero[0]!.s).toBe(0);
    expect(afterExplicitZero[0]!.xf).toBe(afterXfs.xfs[0]);
    // s 없는 셀들도 모두 같은 xf(새 0)를 쓴다.
    expect(afterRefs.filter((r) => r.kind === 'c' && !r.explicit).every((r) => r.xf === afterXfs.xfs[0])).toBe(true);
    expect(XlsxDocument.open(afterBytes).validate().ok).toBe(true);
  });

  it('범위 밖 s 인덱스가 있으면 UNSUPPORTED_FEATURE로 거부하고 문서는 그대로다', async () => {
    const pkg = OoxmlPackage.open(DEMO, { validate: false });
    const sheet1 = pkg.xml('xl/worksheets/sheet1.xml');
    pkg.setXml('xl/worksheets/sheet1.xml', sheet1.replace(/(<c\b[^>]*?\bs=")\d+(")/, '$199$2'));
    const bytes = pkg.save();
    const doc = XlsxDocument.open(bytes);
    const before = await doc.export();
    const result = await doc.execute({ functionId: 'xlsx.styles.compact', request: {} });
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.error.code).toBe('UNSUPPORTED_FEATURE');
      expect((result.error.details as any)?.reason).toBe('indexOutOfRange');
    }
    expect(sameBytes(before, await doc.export())).toBe(true);
  });
});
