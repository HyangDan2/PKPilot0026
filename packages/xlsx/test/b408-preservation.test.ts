/**
 * B408 — XLSX 원본 보존 회귀 게이트.
 *
 * `docs/engineering-b/wo-0004/tools/xlsx-preservation.ts` 계측을 그대로 돌려
 * 18종 Golden Fixture에서 **비대상 파트 변경 0 · 유실 0 · 기능 회귀 0 · 재개방 차이 0**을 단언한다.
 * 계측 수치는 `npm run qa:preservation:b`가 남기는 증빙 JSON과 같은 경로를 쓴다.
 */
import { describe, expect, it } from 'vitest';

import { runPreservation } from '../../../docs/engineering-b/wo-0004/tools/xlsx-preservation.js';

const harness = runPreservation();

describe('B408 — XLSX 원본 보존 (Golden 18종)', () => {
  it('15종 이상의 Golden Fixture에서 파트 유실·비대상 변경·기능 회귀가 0이다', async () => {
    const summary = await harness;
    expect(summary.fixtures.length).toBeGreaterThanOrEqual(15);

    for (const item of summary.fixtures) {
      expect(item.bytes).toBeGreaterThan(0);
      // 무편집 export는 모든 파트를 바이트 동일하게 낸다(컨테이너만 다시 압축).
      expect(item.noop.partSetEqual, `${item.fixture}: 파트 집합`).toBe(true);
      expect(item.noop.partsByteIdentical, `${item.fixture}: no-op 파트 바이트`).toBe(item.parts);
      // 편집은 대상 시트 파트만 바꾼다.
      expect(item.edited.lostParts, `${item.fixture}: 유실 파트`).toEqual([]);
      expect(item.edited.addedParts, `${item.fixture}: 추가 파트`).toEqual([]);
      expect(item.edited.changedNonTargetParts, `${item.fixture}: 비대상 변경`).toEqual([]);
      expect(item.edited.verified, `${item.fixture}: 저장 자기검증`).toBe(true);
      // 다시 쓴 시트에서 원본 기능이 줄지 않는다.
      expect(item.features.regressions, `${item.fixture}: 기능 회귀`).toEqual([]);
      expect(item.objects.lost, `${item.fixture}: 객체 유실`).toEqual([]);
      // 재개방 모델이 편집 결과와 같다.
      expect(item.reopen.compareDiffs, `${item.fixture}: 재개방 차이`).toBe(0);
      expect(item.reopen.exportDiffs, `${item.fixture}: export 차이`).toBe(0);
      expect(item.reopen.editedCellValue, `${item.fixture}: 편집 셀 값`).not.toBeNull();
    }

    expect(summary.totals.changedNonTargetParts).toBe(0);
    expect(summary.totals.lostParts).toBe(0);
    expect(summary.totals.featureRegressions).toBe(0);
    expect(summary.totals.objectLosses).toBe(0);
    expect(summary.totals.reopenDiffs).toBe(0);
  }, 120_000);

  it('매크로·OLE·외부 링크 같은 비대상 객체가 편집 후에도 같은 바이트로 남는다', async () => {
    const summary = await harness;
    const byName = new Map(summary.fixtures.map((item) => [item.fixture, item]));

    const macro = byName.get('16-macro-flagged');
    expect(macro?.objects.before.macro).toBe(1);
    expect(macro?.objects.after.macro).toBe(1);

    const ole = byName.get('17-embedded-ole');
    expect(ole?.objects.after.image).toBeGreaterThanOrEqual(1);

    const external = byName.get('18-external-links');
    expect(external?.objects.after.externalLink).toBe(1);
    expect(external?.features.after.hyperlinks).toBeGreaterThanOrEqual(1);
  }, 120_000);
});
