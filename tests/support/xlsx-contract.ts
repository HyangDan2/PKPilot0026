/**
 * G04 — XLSX 계약 호환성 검증 (WO-0006A A609/G04, Pickle B 엔진）。
 *
 * B의 XLSX 엔진(`packages/xlsx/src/session.ts`)은 A가 소유한 공용 계약을 구현한다.
 * 이 모듈은 **B의 코드를 고치지 않고** 계약이 실제로 지켜지는지 관측한다:
 *
 *  - `XlsxEngineSurface`(`readUsedRange`·`setCellValue`·`preservedParts`) 구현
 *  - `PartStore`(A의 `PackagePartStore`) 위에서 파트 단위 보존
 *  - `ExecutionResult` 봉투와 오류 계약(`TARGET_NOT_FOUND`·`STALE_REVISION`, 실패 무변경)
 *  - `DocumentRevision`(콘텐츠 주소)와 `CommandResult` 필드 집합
 *  - `Capability`·`UnsupportedHandling` 보고
 *
 * 같은 함수가 두 곳에서 쓰인다:
 *  - `tests/core/gate-a6.test.ts` — Gate 판정
 *  - `docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts` — 증빙 JSON
 */
import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { join, resolve } from 'node:path';

import {
  COMMAND_RESULT_FIELDS,
  CONTRACT_VERSION,
  isCommandResult,
  type CapabilityStatus,
  type RangeView,
} from '@pkpilot0026/contracts';
import { OoxmlPackage, PackagePartStore, unzipMap } from '@pkpilot0026/opc';
import {
  XLSX_CAPABILITY,
  XLSX_FUNCTION_IDS,
  XLSX_UNSUPPORTED,
  XlsxDocument,
  xlsxEngine,
} from '@pkpilot0026/xlsx/session';
import { openWorkbook, runCommand } from '@pkpilot0026/xlsx';

export const XLSX_CONTRACT_FIXTURE = 'fixtures/xlsx/advanced-workbook.xlsx';

export interface XlsxContractCheck {
  id: string;
  title: string;
  ok: boolean;
  detail: string;
}

export interface XlsxContractReport {
  format: 'xlsx';
  engine: 'pickle-b';
  fixture: string;
  contractVersion: string;
  ok: boolean;
  checks: XlsxContractCheck[];
  observed: {
    parts: number;
    sheets: string[];
    revisionBefore: string;
    revisionAfter: string;
    exportSha256: string;
    reportedChangedParts: string[];
    actualChangedParts: string[];
    preservedParts: string[];
    unsupported: string[];
    functionIds: string[];
  };
  commandResult: { accepted: boolean; fields: string[]; missingFromContract: string[] };
}

const sha256 = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

function repoRootOf(): string {
  return resolve(new URL('../..', import.meta.url).pathname);
}

/** 두 패키지의 파트를 비교해 실제로 바이트가 달라진 파트를 돌려준다. */
function changedPartNames(before: Uint8Array, after: Uint8Array): string[] {
  const left = unzipMap(before);
  const right = unzipMap(after);
  const names = new Set([...left.keys(), ...right.keys()]);
  const changed: string[] = [];
  for (const name of names) {
    const a = left.get(name);
    const b = right.get(name);
    if (a === undefined || b === undefined || sha256(a) !== sha256(b)) changed.push(name);
  }
  return changed.sort();
}

export async function verifyXlsxContract(repoRoot: string = repoRootOf()): Promise<XlsxContractReport> {
  const fixturePath = join(repoRoot, XLSX_CONTRACT_FIXTURE);
  const original = new Uint8Array(readFileSync(fixturePath));
  const checks: XlsxContractCheck[] = [];
  const push = (id: string, title: string, ok: boolean, detail: string): void => {
    checks.push({ id, title, ok, detail });
  };

  // XC-01 — OfficeEngine 표면
  push(
    'XC-01',
    'OfficeEngine 표면(format·contractVersion·open)',
    xlsxEngine.format === 'xlsx' &&
      xlsxEngine.contractVersion === CONTRACT_VERSION &&
      typeof xlsxEngine.open === 'function',
    `format=${xlsxEngine.format}, contractVersion=${xlsxEngine.contractVersion}, 계약=${CONTRACT_VERSION}`,
  );

  const session = XlsxDocument.open(original);
  const ctx = session.context();

  // XC-02 — DocumentSession + XlsxEngineSurface 구현
  const sessionMembers = ['context', 'inspect', 'execute', 'export'] as const;
  const surfaceMembers = ['readUsedRange', 'setCellValue', 'preservedParts'] as const;
  const missingSession = sessionMembers.filter((name) => typeof (session as unknown as Record<string, unknown>)[name] !== 'function');
  const missingSurface = surfaceMembers.filter((name) => typeof (session as unknown as Record<string, unknown>)[name] !== 'function');
  push(
    'XC-02',
    'DocumentSession·XlsxEngineSurface 메서드',
    missingSession.length === 0 && missingSurface.length === 0,
    `누락 session=[${missingSession.join(',')}] surface=[${missingSurface.join(',')}]`,
  );

  // XC-03 — 인벤토리 모양(PartInventoryEntry·ObjectSummary)
  const inventory = session.inspect();
  const partShapeOk =
    inventory.parts.length > 0 &&
    inventory.parts.every(
      (entry) =>
        typeof entry.partName === 'string' &&
        entry.partName.length > 0 &&
        typeof entry.bytes === 'number' &&
        /^[0-9a-f]{64}$/.test(entry.sha256) &&
        (entry.kind === 'xml' || entry.kind === 'binary'),
    );
  const objectShapeOk =
    inventory.objects.length > 0 &&
    inventory.objects.every(
      (entry) =>
        typeof entry.object.partName === 'string' &&
        typeof entry.object.kind === 'string' &&
        typeof entry.object.locator === 'object',
    );
  push(
    'XC-03',
    'PartInventoryEntry·ObjectSummary 모양',
    partShapeOk && objectShapeOk,
    `parts=${inventory.parts.length}, objects=${inventory.objects.length}, validation.ok=${inventory.validation.ok}`,
  );

  // XC-04 — 리비전 = 콘텐츠 주소, 내보낸 바이트와 일치
  const exportedNoop = await session.export();
  const revisionMatches =
    session.revision.revision === `sha256:${sha256(exportedNoop).slice(0, 12)}:${exportedNoop.length}` &&
    session.identity.contentHash === `sha256:${sha256(original)}`;
  push(
    'XC-04',
    'DocumentRevision이 내보낸 바이트의 콘텐츠 주소다',
    revisionMatches,
    `revision=${session.revision.revision}, export=${exportedNoop.length}B`,
  );

  // 읽을 시트 — 픽스처의 두 번째 시트(없으면 첫 시트)
  const sheetList = await session.execute<{ sheets: Array<{ sheet: string; index: number }> }>({
    functionId: 'xlsx.sheet.list',
    request: {},
  });
  const sheets = sheetList.ok ? sheetList.value.sheets.map((entry) => entry.sheet) : [];
  const targetSheet = sheets[Math.min(1, Math.max(0, sheets.length - 1))] ?? '';
  push(
    'XC-05',
    'xlsx.sheet.list가 ExecutionResult로 시트 목록을 낸다',
    sheetList.ok && sheets.length > 0,
    sheetList.ok ? `sheets=${sheets.join('·')}` : `error=${sheetList.error.code}`,
  );

  // XC-06 — readUsedRange: RangeView + CellValue 종류
  const range = await session.readUsedRange(ctx, targetSheet);
  const cellKinds = new Set(['empty', 'string', 'number', 'boolean', 'error', 'formula']);
  const rangeValue = range.ok ? (range.value as RangeView) : null;
  const rangeOk =
    range.ok &&
    rangeValue !== null &&
    rangeValue.sheet === targetSheet &&
    rangeValue.rows.length > 0 &&
    rangeValue.rows.every((row) => row.every((cell) => cellKinds.has(cell.kind)));
  push(
    'XC-06',
    'readUsedRange가 계약 RangeView·CellValue를 낸다',
    rangeOk,
    range.ok ? `${rangeValue?.address ?? '?'}, rows=${rangeValue?.rows.length ?? 0}` : `error=${range.error.code}`,
  );

  // XC-07 — setCellValue: 성공 시 실제 변경 파트 ⊆ 보고된 changedParts, 그 밖은 바이트 동일
  const targetCell = { sheet: targetSheet, address: 'B2' };
  const beforeSet = session.revision.revision;
  const setResult = await session.setCellValue(ctx, targetCell, { kind: 'string', value: 'WO-0006A G04' });
  const exportedEdited = await session.export();
  const reported = [...setResult.meta.changedParts].sort();
  const actual = changedPartNames(original, exportedEdited);
  const unreported = actual.filter((name) => !reported.includes(name));
  const revisionAfterSet = session.revision.revision;
  const revisionMatchesEdited = revisionAfterSet === `sha256:${sha256(exportedEdited).slice(0, 12)}:${exportedEdited.length}`;
  push(
    'XC-07',
    'setCellValue — changedParts가 실제 변경을 모두 포함하고 비대상 파트는 바이트 동일',
    setResult.ok && unreported.length === 0 && revisionMatchesEdited,
    setResult.ok
      ? `changed=${reported.length}, 실제=${actual.length}, 누락=[${unreported.join(',')}], rev=${revisionAfterSet}`
      : `error=${setResult.error.code}`,
  );

  // XC-08 — 오류 계약: 없는 시트는 TARGET_NOT_FOUND, 문서 무변경
  const missingSheet = await session.setCellValue(ctx, { sheet: '__없는시트__', address: 'A1' }, { kind: 'string', value: 'x' });
  const exportedAfterFailure = await session.export();
  push(
    'XC-08',
    '오류 계약 — TARGET_NOT_FOUND·실패 후 바이트 동일',
    !missingSheet.ok &&
      missingSheet.error.code === 'TARGET_NOT_FOUND' &&
      sha256(exportedAfterFailure) === sha256(exportedEdited),
    missingSheet.ok ? '오류를 성공으로 돌려줬다' : `code=${missingSheet.error.code}, unchanged=${sha256(exportedAfterFailure) === sha256(exportedEdited)}`,
  );

  // XC-09 — 낙관적 잠금: 오래된 리비전은 STALE_REVISION
  const stale = await session.execute({
    functionId: 'xlsx.cell.set',
    request: { sheet: targetSheet, address: 'C3', value: { kind: 'string', value: 'stale' } },
    expectedRevision: beforeSet,
  });
  push(
    'XC-09',
    '낙관적 잠금 — STALE_REVISION 거부',
    !stale.ok && stale.error.code === 'STALE_REVISION',
    stale.ok ? '오래된 리비전을 통과시켰다' : `code=${stale.error.code}`,
  );

  // XC-10 — PartStore(A의 구현) 위에서 동작: digest·toPackage·파트 목록
  const store = new PackagePartStore(OoxmlPackage.open(original, { validate: false }));
  const storeParts = await store.listParts();
  const storeDigestOk =
    storeParts.length === inventory.parts.length &&
    (await Promise.all(storeParts.map((name) => store.partDigest(name)))).every((digest) => /^[0-9a-f]{64}$/.test(digest));
  const storePackage = await store.toPackage();
  const storeRoundTripOk = (() => {
    try {
      return unzipMap(storePackage).size === storeParts.length;
    } catch {
      return false;
    }
  })();
  push(
    'XC-10',
    'PartStore 계약 — 파트 목록·digest·직렬화',
    storeDigestOk && storeRoundTripOk,
    `parts=${storeParts.length}, roundTrip=${storeRoundTripOk}`,
  );

  // XC-11 — preservedParts: 대상 시트 파트를 제외한 파트를 보고하고, 그 파트는 바이트 동일
  const preserved = await session.preservedParts(ctx);
  const preservedUnchanged = preserved.every((name) => {
    const beforeBytes = unzipMap(original).get(name);
    const afterBytes = unzipMap(exportedEdited).get(name);
    return beforeBytes !== undefined && afterBytes !== undefined && sha256(beforeBytes) === sha256(afterBytes);
  });
  push(
    'XC-11',
    'preservedParts가 건드리지 않은 파트를 보고하고 그 파트는 바이트 동일',
    preserved.length > 0 && !preserved.some((name) => reported.includes(name)) && preservedUnchanged,
    `preserved=${preserved.length}, unchanged=${preservedUnchanged}`,
  );

  // XC-12 — 미지원 보고(Capability·UnsupportedHandling)
  const capabilityStatuses = new Set<CapabilityStatus>(['supported', 'preserved-untouched', 'unsupported']);
  const capabilityOk =
    XLSX_CAPABILITY.documentFormats.length === 1 &&
    XLSX_CAPABILITY.documentFormats[0] === 'xlsx' &&
    ['byte-preserving', 'part-preserving', 'semantic'].includes(XLSX_CAPABILITY.preservation) &&
    [...XLSX_CAPABILITY.supports, ...XLSX_CAPABILITY.preserves].every((entry) => capabilityStatuses.has(entry.status)) &&
    XLSX_UNSUPPORTED.policy === 'preserve-and-report' &&
    XLSX_UNSUPPORTED.reportIn === 'meta.unsupported';
  const unsupportedFeatures = [...new Set(setResult.meta.unsupported.map((entry) => entry.feature))].sort();
  push(
    'XC-12',
    'Capability·UnsupportedHandling 보고',
    capabilityOk && unsupportedFeatures.length > 0 && unsupportedFeatures.every((feature) => XLSX_UNSUPPORTED.known.includes(feature) || feature.startsWith('chart.') || feature.startsWith('media.')),
    `capability=${capabilityOk}, unsupported=[${unsupportedFeatures.join(',')}]`,
  );

  // XC-13 — CommandResult(워크벤치 명령 계층)가 공용 봉투와 같은 필드 집합을 쓴다
  const opened = await openWorkbook(original, 'advanced-workbook.xlsx');
  const outcome = await runCommand('describe-engine', {}, {
    workbook: opened.workbook,
    fileName: opened.fileName,
    currentSheet: targetSheet,
  });
  const commandFields = Object.keys(outcome.result).sort();
  const missingFields = COMMAND_RESULT_FIELDS.filter((field) => !(field in outcome.result));
  push(
    'XC-13',
    'CommandResult — 공용 봉투 필드 집합',
    isCommandResult(outcome.result) && missingFields.length === 0,
    `fields=${commandFields.length}, 누락=[${missingFields.join(',')}], accepted=${isCommandResult(outcome.result)}`,
  );

  // XC-14 — 함수 카탈로그가 포맷 접두·중복 없이 노출된다
  const uniqueIds = new Set(XLSX_FUNCTION_IDS);
  push(
    'XC-14',
    'XLSX 함수 카탈로그(접두·중복)',
    uniqueIds.size === XLSX_FUNCTION_IDS.length && [...uniqueIds].every((id) => id.startsWith('xlsx.')),
    `functions=${XLSX_FUNCTION_IDS.join('·')}`,
  );

  return {
    format: 'xlsx',
    engine: 'pickle-b',
    fixture: XLSX_CONTRACT_FIXTURE,
    contractVersion: CONTRACT_VERSION,
    ok: checks.every((check) => check.ok),
    checks,
    observed: {
      parts: inventory.parts.length,
      sheets,
      revisionBefore: beforeSet,
      revisionAfter: revisionAfterSet,
      exportSha256: sha256(exportedEdited),
      reportedChangedParts: reported,
      actualChangedParts: actual,
      preservedParts: preserved,
      unsupported: unsupportedFeatures,
      functionIds: [...XLSX_FUNCTION_IDS],
    },
    commandResult: {
      accepted: isCommandResult(outcome.result),
      fields: commandFields,
      missingFromContract: missingFields,
    },
  };
}
