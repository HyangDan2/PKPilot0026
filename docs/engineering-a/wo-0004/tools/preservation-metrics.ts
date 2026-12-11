/**
 * WO-0004A — 보존 계측 증빙 생성기.
 *
 * `tests/support/preservation.ts`의 계측 함수를 그대로 써서 모든 골든·기존 픽스처의
 * 비대상 파트 바이트 동일률, 관계·콘텐츠 타입 정합성, 리비전, 이미지·차트·임베디드·테마·
 * 스타일·폰트 보존, 재열기 성공을 JSON으로 남긴다.
 *
 * 실행: `npx tsx docs/engineering-a/wo-0004/tools/preservation-metrics.ts`
 * 출력: `docs/engineering-a/wo-0004/evidence/preservation-metrics.json`
 */
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { measureAll, type PreservationMeasurement } from '../../../../tests/support/preservation.js';

const here = dirname(fileURLToPath(import.meta.url));
const outPath = resolve(here, '../evidence/preservation-metrics.json');

function rate(preserved: number, total: number): number {
  return total === 0 ? 1 : preserved / total;
}

function summarize(measurements: PreservationMeasurement[]) {
  const edits = measurements.filter((entry) => entry.edit !== null);
  const unrelatedIdentity = rate(
    edits.reduce((sum, entry) => sum + entry.edit!.diff.unrelatedByteIdentity, 0),
    edits.length,
  );
  return {
    generatedAt: new Date().toISOString(),
    fixtures: measurements.length,
    pptx: measurements.filter((entry) => entry.format === 'pptx').length,
    docx: measurements.filter((entry) => entry.format === 'docx').length,
    partsMeasured: measurements.reduce((sum, entry) => sum + entry.parts, 0),
    // Gate A4 수치 (분자/분모를 함께 남겨 재계산 가능하게 한다)
    noopBytePreservation: {
      preserved: measurements.filter((entry) => entry.noop.byteIdentical).length,
      total: measurements.length,
    },
    reopenSuccess: {
      preserved: edits.filter((entry) => entry.edit!.reopened).length,
      total: edits.length,
    },
    unrelatedPartChanges: edits.reduce((sum, entry) => sum + entry.edit!.diff.unrelatedChanged.length, 0),
    unrelatedByteIdentityRate: unrelatedIdentity,
    relationshipErrors: edits.reduce(
      (sum, entry) =>
        sum +
        entry.edit!.structure.danglingRelationships +
        entry.edit!.structure.duplicateRelationshipIds,
      0,
    ),
    contentTypeErrors: edits.reduce((sum, entry) => sum + entry.edit!.structure.partsWithoutContentType, 0),
    dataLoss: edits.filter((entry) => entry.edit!.diff.removed.length > 0 || entry.edit!.objectCountAfter < entry.edit!.objectCountBefore).length,
    imageLoss: edits.filter((entry) => entry.edit!.media.preserved < entry.edit!.media.total).length,
    chartLoss: edits.filter((entry) => entry.edit!.charts.preserved < entry.edit!.charts.total).length,
    embeddedLoss: edits.filter((entry) => entry.edit!.embeddings.preserved < entry.edit!.embeddings.total).length,
    themeLoss: edits.filter((entry) => entry.edit!.themes.preserved < entry.edit!.themes.total).length,
    styleLoss: edits.filter((entry) => entry.edit!.styles.preserved < entry.edit!.styles.total).length,
    fontLoss: edits.filter((entry) => entry.edit!.fonts.preserved < entry.edit!.fonts.total).length,
    falseSuccess: measurements.filter((entry) => entry.failures.length > 0).length,
  };
}

async function main() {
  const measurements = await measureAll();
  const summary = summarize(measurements);
  mkdirSync(dirname(outPath), { recursive: true });
  writeFileSync(outPath, `${JSON.stringify({ summary, measurements }, null, 2)}\n`);

  const failing = measurements.filter((entry) => entry.failures.length > 0);
  console.log(`fixtures ${summary.fixtures} (pptx ${summary.pptx} / docx ${summary.docx}) · parts ${summary.partsMeasured}`);
  console.log(
    `no-op byte ${summary.noopBytePreservation.preserved}/${summary.noopBytePreservation.total} · ` +
      `reopen ${summary.reopenSuccess.preserved}/${summary.reopenSuccess.total} · ` +
      `unrelated changes ${summary.unrelatedPartChanges} · identity ${(summary.unrelatedByteIdentityRate * 100).toFixed(2)}%`,
  );
  console.log(
    `rels ${summary.relationshipErrors} · contentTypes ${summary.contentTypeErrors} · dataLoss ${summary.dataLoss} · ` +
      `imageLoss ${summary.imageLoss} · chartLoss ${summary.chartLoss} · themeLoss ${summary.themeLoss} · styleLoss ${summary.styleLoss} · fontLoss ${summary.fontLoss}`,
  );
  for (const entry of failing) {
    console.log(`FAIL ${entry.file}: ${entry.failures.join(' | ')}`);
  }
  console.log(`evidence: ${outPath}`);
  if (failing.length > 0) process.exitCode = 1;
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
