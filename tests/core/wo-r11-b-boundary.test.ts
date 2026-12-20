/**
 * WO-R11-B — D-1 정적 테스트: Workbench가 엔진 내부를 직접 참조하지 않고 계약/커널 경계만 쓴다.
 *
 * 검증 항목:
 *  1. `apps/workbench/src`가 `@pkpilot0026/pptx`·`@pkpilot0026/docx`·`@pkpilot0026/opc`(엔진 내부 패키지)를
 *     직접 import하지 않는다(값·타입 모두 0건).
 *  2. 상대 경로로 `packages/`(엔진 구현)를 직접 가리키지 않는다.
 *  3. XLSX **편집** 함수(§B 공동 확인 §1.4의 금지 목록)를 직접 import하지 않는다. 읽기 전용·타입·
 *     Worker 프로토콜(`readXlsxBrowser`·`probeFormat`·`readZip` 등)은 허용한다.
 *
 * 현재 코드에는 R1.0 Workbench가 남긴 직접 import가 있다 — 아래 `KNOWN_VIOLATIONS`에 정확히
 * 기록해 **새 위반이 생기면 실패**하게 고정한다. 이 항목들은 R1.1 Workbench의 `XlsxDocument.execute`
 * 경유 전환(계약 20함수 등록 + Workbench 세션 배선, A의 `feat/r11-a-contract-engine` 및 core
 * 히스토리 옵션/`markSaved`(D-7) 랜딩 뒤)에서 제거한다. 이 테스트 파일은 B 소유 신규 파일이며
 * A의 기존 gate 테스트(`gate-a6` 등)는 수정하지 않는다.
 */
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../..');
const workbenchSrc = join(repoRoot, 'apps/workbench/src');

function walk(dir: string): string[] {
  const out: string[] = [];
  for (const name of readdirSync(dir)) {
    const full = join(dir, name);
    if (statSync(full).isDirectory()) out.push(...walk(full));
    else if (/\.(ts|tsx)$/.test(name)) out.push(full);
  }
  return out.sort();
}

const FORBIDDEN_ENGINE_PACKAGES = ['@pkpilot0026/pptx', '@pkpilot0026/docx', '@pkpilot0026/opc'];

/**
 * 기존 R1.0 Workbench Office 어댑터(`office.ts`)가 PPTX/DOCX 엔진 클래스를 직접 생성한다.
 * D-1의 원래 정의는 XLSX 편집 함수 금지이고, 이 4개는 계약 `OfficeEngine`/세션 경계로 전환할
 * A 연동 협의 항목으로 보고한다 — 새 엔진 직접 import는 여기에 추가하지 않는다.
 */
const KNOWN_ENGINE_PACKAGE_IMPORTS: Readonly<Record<string, readonly string[]>> = {
  'apps/workbench/src/lib/office.ts': [
    '@pkpilot0026/pptx',
    '@pkpilot0026/docx',
    '@pkpilot0026/pptx/create',
    '@pkpilot0026/docx/create',
  ],
};

/**
 * §1.4 금지 목록(XLSX 편집 함수). 읽기 전용(`readXlsxBrowser`·`probeFormat`·타입·Worker 프로토콜)은
 * 목록에 없다.
 */
const FORBIDDEN_XLSX_EDIT_FUNCTIONS = new Set([
  'setCellValue',
  'setCellInput',
  'setCellStyle',
  'clearCell',
  'writeRange',
  'writeRangeValues',
  'clearRange',
  'clearRangeValues',
  'setRangeStyle',
  'styleRangeValues',
  'mergeRange',
  'unmergeRange',
  'addSheet',
  'addSheetAt',
  'renameSheet',
  'removeSheet',
  'addSheetToPackage',
  'renameSheetInPackage',
  'deleteSheetFromPackage',
  'duplicateSheetInPackage',
  'updateTable',
  'setChartTitle',
  'replacePartInPackage',
]);

/**
 * 현재(2026-12-20, beta@d0feb1b 기반) R1.0 Workbench가 남긴 직접 import — R1.1 전환 대상.
 * 새 항목을 여기 추가하지 않는다(추가하면 D-1 실패가 정당하다). 전환되면 이 목록에서 지운다.
 */
const KNOWN_VIOLATIONS: Readonly<Record<string, readonly string[]>> = {
  'apps/workbench/src/App.tsx': [
    'addSheet',
    'addSheetToPackage',
    'clearRange',
    'deleteSheetFromPackage',
    'duplicateSheetInPackage',
    'mergeRange',
    'removeSheet',
    'renameSheet',
    'renameSheetInPackage',
    'setCellInput',
    'setRangeStyle',
    'unmergeRange',
  ],
  'apps/workbench/src/lib/xlsx-save.ts': ['setCellInput'],
};

interface ImportRecord {
  readonly source: string;
  readonly typeOnly: boolean;
  readonly specifiers: readonly string[];
}

/** import/export 선언과 동적 import에서 모듈 원천과 값 지정자를 뽑는다(간이 파서). */
function parseImports(text: string): ImportRecord[] {
  const records: ImportRecord[] = [];
  const pattern = /\b(import|export)\s+(type\s+)?([\s\S]*?)\s+from\s+['"]([^'"]+)['"]/g;
  for (const match of text.matchAll(pattern)) {
    const typeOnly = match[2] !== undefined;
    const clause = match[3] ?? '';
    const source = match[4] ?? '';
    const specifiers: string[] = [];
    const braces = /\{([\s\S]*?)\}/.exec(clause);
    if (braces !== null) {
      for (const item of (braces[1] ?? '').split(',')) {
        const trimmed = item.trim();
        if (trimmed === '' || trimmed.startsWith('type ')) continue;
        const name = trimmed.split(/\s+as\s+/)[0]?.trim() ?? '';
        if (name !== '') specifiers.push(name);
      }
    }
    const beforeBraces = clause.replace(/\{[\s\S]*?\}/, '').trim();
    if (beforeBraces !== '' && !beforeBraces.startsWith('*')) {
      const defaultName = /^([A-Za-z_$][\w$]*)/.exec(beforeBraces)?.[1];
      if (defaultName !== undefined && defaultName !== 'from') specifiers.push(defaultName);
    }
    records.push({ source, typeOnly, specifiers });
  }
  for (const match of text.matchAll(/\bimport\s*\(\s*['"]([^'"]+)['"]\s*\)/g)) {
    records.push({ source: match[1] ?? '', typeOnly: false, specifiers: [] });
  }
  return records;
}

const files = walk(workbenchSrc).map((full) => ({
  full,
  rel: relative(repoRoot, full).replaceAll('\\', '/'),
  text: readFileSync(full, 'utf8'),
}));

describe('WO-R11-B D-1 — Workbench 경계 정적 검사', () => {
  it('① Workbench는 엔진 내부 패키지(pptx·docx·opc)를 허용 목록 밖에서 직접 import하지 않는다', () => {
    const violations: string[] = [];
    for (const file of files) {
      const allowed = new Set(KNOWN_ENGINE_PACKAGE_IMPORTS[file.rel] ?? []);
      for (const record of parseImports(file.text)) {
        if (!FORBIDDEN_ENGINE_PACKAGES.some((pkg) => record.source === pkg || record.source.startsWith(`${pkg}/`))) continue;
        if (!allowed.has(record.source)) violations.push(`${file.rel} :: ${record.source}`);
      }
    }
    expect(violations).toEqual([]);
    // 허용 목록(office.ts 4개) 외에 `@pkpilot0026/opc` 직접 import가 없다.
    const opcImports = files.flatMap((file) =>
      parseImports(file.text)
        .filter((record) => record.source === '@pkpilot0026/opc' || record.source.startsWith('@pkpilot0026/opc/'))
        .map((record) => `${file.rel} :: ${record.source}`),
    );
    expect(opcImports).toEqual([]);
  });

  it('② 상대 경로로 packages/(엔진 구현)를 직접 가리키지 않는다', () => {
    const violations: string[] = [];
    for (const file of files) {
      for (const record of parseImports(file.text)) {
        if (!record.source.startsWith('.')) continue;
        const resolved = resolve(dirname(file.full), record.source);
        const rel = relative(repoRoot, resolved).replaceAll('\\', '/');
        if (rel.startsWith('packages/')) violations.push(`${file.rel} :: ${record.source}`);
      }
    }
    expect(violations).toEqual([]);
  });

  it('③ XLSX 편집 함수 직접 import는 허용 목록(현재 위반) 밖에 없다', () => {
    const actual: Record<string, string[]> = {};
    for (const file of files) {
      for (const record of parseImports(file.text)) {
        if (record.typeOnly) continue;
        if (record.source !== '@pkpilot0026/xlsx' && !record.source.startsWith('@pkpilot0026/xlsx/')) continue;
        for (const specifier of record.specifiers) {
          if (!FORBIDDEN_XLSX_EDIT_FUNCTIONS.has(specifier)) continue;
          (actual[file.rel] ??= []).push(specifier);
        }
      }
    }
    const normalized: Record<string, string[]> = {};
    for (const [file, names] of Object.entries(actual)) normalized[file] = [...new Set(names)].sort();

    // 새 위반 0건.
    const newViolations: string[] = [];
    for (const [file, names] of Object.entries(normalized)) {
      const known = new Set(KNOWN_VIOLATIONS[file] ?? []);
      for (const name of names) if (!known.has(name)) newViolations.push(`${file} :: ${name}`);
    }
    expect(newViolations).toEqual([]);

    // 기록된 허용 목록이 실제와 어긋나지 않는다(제거된 항목은 목록에서도 지운다).
    const staleEntries: string[] = [];
    for (const [file, names] of Object.entries(KNOWN_VIOLATIONS)) {
      const current = new Set(normalized[file] ?? []);
      for (const name of names) if (!current.has(name)) staleEntries.push(`${file} :: ${name}`);
    }
    expect(staleEntries).toEqual([]);
  });

  it('참고 — SnapshotHistory는 아직 2개 파일(정의+사용)에 남아 있다(R1.1 전환 대기, 늘어나면 실패)', () => {
    // 제거 선행 조건: App.tsx XLSX 편집을 XlsxDocument.execute로 전환해야 하며, 병합 체인 종료(D-7)
    // 표면(`markSaved`·`HistoryOptions.breakChain`)은 A의 core 랜딩 후 연결한다.
    const holders = walk(workbenchSrc)
      .map((full) => relative(repoRoot, full).replaceAll('\\', '/'))
      .filter((rel) => readFileSync(join(repoRoot, rel), 'utf8').includes('SnapshotHistory'));
    expect(holders).toEqual(['apps/workbench/src/App.tsx', 'apps/workbench/src/lib/history.ts']);
  });
});
