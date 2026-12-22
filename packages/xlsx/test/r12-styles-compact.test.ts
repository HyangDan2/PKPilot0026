/**
 * R1.2 Contract v1.2.0 — `xlsx.styles.compact` 회귀 테스트 (§6.2).
 *
 * 미사용 cellXfs 제거·전 시트 s 재매핑·count 갱신·dryRun(쓰기 없음)·No-op 원문 바이트 보존·
 * 범위 밖 s 인덱스 거부(문서 무변경)·재개방·재호출 멱등.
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

describe('R1.2 xlsx.styles.compact — 미사용 cellXfs 정리', () => {
  it('dryRun은 계산만 하고 파트·리비전을 바꾸지 않는다', async () => {
    const doc = XlsxDocument.open(DEMO);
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
    const doc = XlsxDocument.open(DEMO);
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
    // 보존된 xf는 원문 그대로이고 제거된 xf만 사라졌다.
    for (const xf of afterXfs.xfs) expect(beforeXfs.xfs).toContain(xf);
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
